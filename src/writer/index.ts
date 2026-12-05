import { invalidInput } from '../core/errors';
import { createExcelBlob, createExcelBuffer, PackageParts } from '../core/zip-manager';
import {
  drawingPath,
  drawingRelsPath,
  drawingTargetFor,
  generateDrawingPartXml,
  generateDrawingRelsXml,
  imageContentTypes,
  prepareDrawings,
} from '../core/drawings';
import type { SheetImage } from '../core/drawings';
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
  generateHyperlinkRelsXml,
  drawingRelationshipIdFor,
  sheetRelsPath,
  filterDatabaseNames,
  SheetGenerationOptions,
} from '../core/xml-templates';
import { StyleManager } from '../core/style-manager';
import { validateSheetNames } from '../core/sheet-name';
import { rowIndexes } from '../core/rows';
import { splitCell } from '../core/cells';
import { prepareHyperlinks, withHyperlinkStyles } from '../core/hyperlinks';
import { printDefinedNames } from '../core/sheet-setup';
import { userDefinedNames } from '../core/defined-names';
import {
  AutoFilter,
  CellValue,
  DefinedNameInput,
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
  state?: SheetState;
  autoWidth?: boolean;
  autoFilter?: AutoFilter;
}

export interface ExcelWriterOptions {
  creator?: string;
  title?: string;
  subject?: string;
  sharedStrings?: boolean;
  definedNames?: DefinedNameInput[];
}

export interface ExcelData {
  data: CellValue[][];
  validations?: CellValidation[];
  styles?: Record<string, CellStyle>;
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  hyperlinks?: Hyperlink[];
  images?: SheetImage[];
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

  private generateFiles(data: ExcelData[]): PackageParts {
    const sheetCount = data.length;

    const shared = this._options.sharedStrings ? this.buildSharedStrings(data) : null;
    const hasSharedStrings = !!shared && shared.list.length > 0;

    const styleManager = new StyleManager();
    const sheetLinks = data.map(sheetData => prepareHyperlinks(sheetData.hyperlinks));
    const drawings = prepareDrawings(data.map(sheetData => sheetData.images));

    const sheetNames = data.map((sheet, index) => sheet.options?.name || `Sheet${index + 1}`);
    validateSheetNames(sheetNames);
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
      const sheetOptions: SheetGenerationOptions = {
        ...sheetData.options,
        mergeCells: sheetData.mergeCells,
        conditionalFormats: sheetData.conditionalFormats,
        sharedStrings: hasSharedStrings ? shared!.map : undefined,
        drawingRelationshipId: drawings[index]
          ? drawingRelationshipIdFor(sheetLinks[index])
          : undefined,
      };

      const sheetXml = generatePreparedSheetXml(
        sheetData.data,
        sheetData.validations || [],
        sheetData.styles || {},
        styleManager,
        sheetOptions,
        sheetLinks[index]
      );

      worksheetEntries.push({
        path: `xl/worksheets/sheet${sheetIndex}.xml`,
        xml: sheetXml,
        relsPath: sheetRelsPath(sheetIndex),
        rels: generateHyperlinkRelsXml(sheetLinks[index], drawingTargetFor(drawings[index])),
      });
    });

    const files: PackageParts = {};

    files['[Content_Types].xml'] = generateContentTypesXml(
      sheetCount,
      hasSharedStrings,
      imageContentTypes(drawings)
    );

    for (const drawing of drawings) {
      if (!drawing) continue;
      files[drawingPath(drawing)] = generateDrawingPartXml(drawing);
      files[drawingRelsPath(drawing)] = generateDrawingRelsXml(drawing);
      drawing.images.forEach((entry, index) => {
        files[drawing.mediaPaths[index]] = entry.data;
      });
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
          data.map(sheetData => sheetData.options?.pageSetup)
        ),
        ...userDefinedNames(this._options.definedNames, sheetNames),
      ],
      sheetStates
    );

    files['xl/styles.xml'] = generateStylesXml(styleManager);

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

    return files;
  }

  private buildSharedStrings(data: ExcelData[]): { map: Map<string, number>; list: string[] } {
    const map = new Map<string, number>();
    const list: string[] = [];

    data.forEach(sheetData => {
      rowIndexes(sheetData.data).forEach(index => {
        sheetData.data[index].forEach(cell => {
          const { formula, value } = splitCell(cell);
          if (formula === undefined && typeof value === 'string' && !map.has(value)) {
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
