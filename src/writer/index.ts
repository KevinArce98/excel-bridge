import { invalidInput } from '../core/errors';
import { createExcelBlob, createExcelBuffer } from '../core/zip-manager';
import { attachmentContentTypes, newPackageCounters, prepareAttachments } from '../core/drawings';
import type {
  SheetChart,
  SheetImage,
  SheetNote,
  SheetPivotTable,
  SheetTable,
  SheetThreadedComment,
} from '../core/drawings';
import {
  generatePreparedSheetXml,
  generateStylesXml,
  generateSharedStringsXml,
  generateContentTypesXml,
  generateWorkbookXml,
  generateWorkbookRelsXml,
  generateRootRelsXml,
  generateCorePropsXml,
  generateAppPropsXml,
  generateSheetRelationships,
  sheetRelsPath,
  filterDatabaseNames,
  SheetGenerationOptions,
} from '../core/xml-templates';
import { StyleManager } from '../core/style-manager';
import { validateSheetNames } from '../core/sheet-name';
import { rowIndexes } from '../core/rows';
import { isRichText, splitCell } from '../core/cells';
import { prepareHyperlinks, withHyperlinkStyles } from '../core/hyperlinks';
import { checkPart, printDefinedNames } from '../core/parts';
import type {
  DefinedNamesPart,
  PageSetupPart,
  SheetProtectionPart,
  SheetViewPart,
  TableStylePart,
  WorkbookProtectionPart,
} from '../core/parts';
import {
  AutoFilter,
  CellValue,
  RichTextCell,
  CellValidation,
  CellStyle,
  ConditionalFormat,
  Hyperlink,
  SheetLayout,
  SheetState,
} from '../core/types';

export type {
  AutoFilter,
  CellValue,
  CellValidation,
  CellStyle,
  ConditionalFormat,
  DataValidationType,
  DataValidationOperator,
  ErrorCell,
  ExcelErrorValue,
  FormulaCell,
  FormulaResult,
  Hyperlink,
  SheetLayout,
  SheetState,
  TextCell,
} from '../core/types';
export { dataValidation } from './validation';
export { hyperlink } from './hyperlink';
export type { HyperlinkOptions } from './hyperlink';

export interface SheetOptions extends SheetLayout {
  name?: string;
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  protection?: SheetProtectionPart;
  state?: SheetState;
  autoWidth?: boolean;
  autoFilter?: AutoFilter;
}

export type PackageParts = Map<string, string | Uint8Array>;

export interface ExcelWriterOptions {
  creator?: string;
  title?: string;
  subject?: string;
  sharedStrings?: boolean;
  definedNames?: DefinedNamesPart;
  protection?: WorkbookProtectionPart;
  tableStyles?: TableStylePart[];
  transform?: (parts: PackageParts) => void;
}

export interface ExcelData {
  data: CellValue[][];
  validations?: CellValidation[];
  styles?: Record<string, CellStyle>;
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  hyperlinks?: Hyperlink[];
  images?: SheetImage[];
  charts?: SheetChart[];
  notes?: SheetNote[];
  tables?: SheetTable[];
  threadedComments?: SheetThreadedComment[];
  pivotTables?: SheetPivotTable[];
  options?: SheetOptions;
}

export class ExcelWriter {
  private _options: ExcelWriterOptions;

  constructor(options: ExcelWriterOptions = {}) {
    this._options = {
      creator: 'Excel Bridge',
      ...options,
    };
  }

  createWorkbook(data: ExcelData[]): Blob {
    const files = this.generateFiles(data);
    return createExcelBlob(files);
  }

  createWorkbookBuffer(data: ExcelData[]): Uint8Array {
    const files = this.generateFiles(data);
    return createExcelBuffer(files);
  }

  private generateFiles(data: ExcelData[]): Record<string, string | Uint8Array> {
    const sheetCount = data.length;

    const shared = this._options.sharedStrings ? this.buildSharedStrings(data) : null;
    const hasSharedStrings = !!shared && shared.list.length > 0;

    const styleManager = new StyleManager(true);
    const sheetLinks = data.map(sheetData => prepareHyperlinks(sheetData.hyperlinks));
    const tableStyleList = this._options.tableStyles;
    const tableStyles = tableStyleList?.length
      ? (checkPart<TableStylePart>(tableStyleList[0], 'tableStyle') as TableStylePart).list(
          tableStyleList,
          xml => styleManager.addDxf(xml)
        )
      : undefined;
    const sheetNames = data.map((sheet, index) => sheet.options?.name || `Sheet${index + 1}`);
    validateSheetNames(sheetNames);
    const counters = { ...newPackageCounters(data), tableStyles: tableStyles?.names };
    const workbook = { names: sheetNames, sheets: data, styles: styleManager };
    const attachments = data.map(sheetData => prepareAttachments(counters, sheetData, workbook));

    const sheetStates = data.map(sheet => sheet.options?.state ?? 'visible');

    if (!sheetStates.includes('visible')) {
      throw invalidInput('At least one sheet must be visible');
    }

    data.forEach((sheetData, index) => {
      const styles = withHyperlinkStyles(sheetData.styles, sheetLinks[index]);
      if (!styles) return;
      for (const key of Object.keys(sheetData.styles ?? {})) styleManager.getStyleId(styles[key]);
      for (const link of sheetLinks[index]) styleManager.getStyleId(styles[link.anchor]);
    });

    const worksheetEntries: Array<{ path: string; xml: string; relsPath: string; rels: string }> =
      [];

    data.forEach((sheetData, index) => {
      const sheetIndex = index + 1;
      const relationships = generateSheetRelationships(sheetLinks[index], attachments[index]);
      const sheetOptions: SheetGenerationOptions = {
        ...sheetData.options,
        mergeCells: sheetData.mergeCells,
        conditionalFormats: sheetData.conditionalFormats,
        sharedStrings: hasSharedStrings ? shared!.map : undefined,
        attachmentXml: relationships.xml,
        counters,
      };

      const prepared = attachments[index].reduce(
        (sheet, attachment) => ({
          data: attachment.data ?? sheet.data,
          styles: attachment.styles ?? sheet.styles,
        }),
        sheetData
      );
      const sheetXml = generatePreparedSheetXml(
        prepared.data,
        sheetData.validations || [],
        prepared.styles || {},
        styleManager,
        sheetOptions,
        sheetLinks[index]
      );

      worksheetEntries.push({
        path: `xl/worksheets/sheet${sheetIndex}.xml`,
        xml: sheetXml,
        relsPath: sheetRelsPath(sheetIndex),
        rels: relationships.rels,
      });
    });

    const files: Record<string, string | Uint8Array> = {};

    files['[Content_Types].xml'] = generateContentTypesXml(
      sheetCount,
      hasSharedStrings,
      attachmentContentTypes(attachments)
    );

    for (const attachment of attachments.flat()) {
      for (const [path, content] of attachment.parts) files[path] = content;
    }

    files['_rels/.rels'] = generateRootRelsXml();

    files['xl/_rels/workbook.xml.rels'] = generateWorkbookRelsXml(sheetCount, hasSharedStrings);

    files['xl/workbook.xml'] = generateWorkbookXml(
      sheetNames,
      [
        ...filterDatabaseNames(
          sheetNames,
          data.map(sheetData => sheetData.options?.autoFilter)
        ),
        ...printDefinedNames(
          sheetNames,
          data.map(sheetData => checkPart<PageSetupPart>(sheetData.options?.pageSetup, 'pageSetup'))
        ),
        ...(checkPart<DefinedNamesPart>(this._options.definedNames, 'definedNames')?.resolve(
          sheetNames
        ) ?? []),
      ],
      sheetStates,
      checkPart<WorkbookProtectionPart>(this._options.protection, 'workbookProtection')?.xml
    );

    files['xl/styles.xml'] = generateStylesXml(styleManager, tableStyles?.xml);

    worksheetEntries.forEach(entry => {
      files[entry.path] = entry.xml;
      if (entry.rels) {
        files[entry.relsPath] = entry.rels;
      }
    });

    if (hasSharedStrings) {
      files['xl/sharedStrings.xml'] = generateSharedStringsXml(shared!.list);
    }

    files['docProps/core.xml'] = generateCorePropsXml(
      this._options.creator,
      this._options.title,
      this._options.subject
    );
    files['docProps/app.xml'] = generateAppPropsXml();

    for (const attachment of attachments.flat()) attachment.finish?.(files);

    return this.transform(files);
  }

  private transform(
    files: Record<string, string | Uint8Array>
  ): Record<string, string | Uint8Array> {
    const { transform } = this._options;
    if (!transform) return files;
    const parts: PackageParts = new Map(Object.entries(files));
    transform(parts);
    for (const [path, content] of parts) {
      if (typeof content !== 'string' && !(content instanceof Uint8Array)) {
        throw invalidInput(`transform left part "${path}" as neither a string nor a Uint8Array`);
      }
    }
    return Object.fromEntries(parts);
  }

  private buildSharedStrings(data: ExcelData[]): {
    map: Map<unknown, number>;
    list: Array<string | RichTextCell>;
  } {
    const map = new Map<unknown, number>();
    const list: Array<string | RichTextCell> = [];

    data.forEach(sheetData => {
      rowIndexes(sheetData.data).forEach(index => {
        sheetData.data[index].forEach(cell => {
          const { formula, value } = splitCell(cell);
          const shareable = typeof value === 'string' || isRichText(value);
          if (formula === undefined && shareable && !map.has(value)) {
            map.set(value, list.length);
            list.push(value);
          }
        });
      });
    });

    return { map, list };
  }
}

export const createExcelFile = (data: CellValue[][], options?: ExcelWriterOptions): Blob =>
  new ExcelWriter(options).createWorkbook([{ data }]);

export const createExcelFileBuffer = (
  data: CellValue[][],
  options?: ExcelWriterOptions
): Uint8Array => new ExcelWriter(options).createWorkbookBuffer([{ data }]);
