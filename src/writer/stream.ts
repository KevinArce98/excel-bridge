import { Zip, ZipDeflate, ZipPassThrough, strToU8 } from 'fflate';
import { StyleManager } from '../core/style-manager';
import {
  generateRowXml,
  generateContentTypesXml,
  generateWorkbookXml,
  generateWorkbookRelsXml,
  generateRootRelsXml,
  generateCorePropsXml,
  generateAppPropsXml,
  generateStylesXml,
  generateSheetViewsXml,
  generateMergeCellsXml,
  generateAutoFilterXml,
  generateHyperlinksXml,
  generateSheetRelationships,
  generateWorksheetStart,
  generateWorksheetEnd,
  sheetRelsPath,
  filterDatabaseNames,
} from '../core/xml-templates';
import { calculateColumnWidths, generateColsXml } from '../core/column-width';
import { attachmentContentTypes, newPackageCounters, prepareAttachments } from '../core/drawings';
import type { SheetImage, SheetNote, SheetTable } from '../core/drawings';
import { generateSheetFormatPrXml } from '../core/sheet-setup';
import { checkPart, printDefinedNames, sheetPrXml } from '../core/parts';
import type {
  DefinedNamesPart,
  PageSetupPart,
  SheetProtectionPart,
  SheetRulesPart,
  SheetViewPart,
  WorkbookProtectionPart,
} from '../core/parts';
import { validateSheetNames } from '../core/sheet-name';
import { prepareLayout } from '../core/sheet-layout';
import { prepareHyperlinks, withHyperlinkStyles } from '../core/hyperlinks';
import { invalidInput } from '../core/errors';
import { AutoFilter, CellValue, CellStyle, Hyperlink, SheetLayout } from '../core/types';
import type { ExcelWriterOptions } from './index';

const ROW_BATCH_CHARACTERS = 65_536;

export interface StreamingSheetInput extends SheetLayout {
  name?: string;
  rows: Iterable<CellValue[]> | AsyncIterable<CellValue[]>;
  styles?: Record<string, CellStyle>;
  mergeCells?: string[];
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  images?: SheetImage[];
  notes?: SheetNote[];
  tables?: SheetTable[];
  rules?: SheetRulesPart;
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  protection?: SheetProtectionPart;
  autoWidth?: boolean;
  autoWidthRows?: number;
}

const DEFAULT_AUTO_WIDTH_ROWS = 1000;

type RowSource = StreamingSheetInput['rows'];

const rowIterator = (rows: RowSource): Iterator<CellValue[]> | AsyncIterator<CellValue[]> =>
  Symbol.asyncIterator in rows
    ? (rows as AsyncIterable<CellValue[]>)[Symbol.asyncIterator]()
    : (rows as Iterable<CellValue[]>)[Symbol.iterator]();

const takeRows = async (
  iterator: Iterator<CellValue[]> | AsyncIterator<CellValue[]>,
  count: number
): Promise<CellValue[][]> => {
  const taken: CellValue[][] = [];
  while (taken.length < count) {
    const next = await iterator.next();
    if (next.done) break;
    taken.push(next.value);
  }
  return taken;
};

async function* sampleThenRest(
  sample: CellValue[][],
  iterator: Iterator<CellValue[]> | AsyncIterator<CellValue[]>
): AsyncGenerator<CellValue[]> {
  try {
    yield* sample;
    for (let next = await iterator.next(); !next.done; next = await iterator.next()) {
      yield next.value;
    }
  } finally {
    await iterator.return?.();
  }
}

const autoWidthRowCount = (sheet: StreamingSheetInput): number => {
  const count = sheet.autoWidthRows ?? DEFAULT_AUTO_WIDTH_ROWS;
  if (!Number.isInteger(count) || count < 1) {
    throw invalidInput(`autoWidthRows ${count} must be a whole number above 0`);
  }
  return count;
};

const hasFrozenSplit = (freezePane?: { row?: number; col?: number }): boolean =>
  !!freezePane && ((freezePane.row ?? 0) > 0 || (freezePane.col ?? 0) > 0);

const overlay = (base: CellValue[] = [], cells: CellValue[]): CellValue[] => {
  const row = [...base];
  cells.forEach((cell, col) => {
    if (cell !== undefined) row[col] = cell;
  });
  return row;
};

const validateStyles = (sheets: StreamingSheetInput[]): void => {
  const probe = new StyleManager();
  sheets.forEach(sheet =>
    Object.values(sheet.styles ?? {}).forEach(style => probe.getStyleId(style))
  );
};

export async function* createExcelWorkbookStream(
  sheets: StreamingSheetInput[],
  options: ExcelWriterOptions = {}
): AsyncGenerator<Uint8Array, void, unknown> {
  const sheetNames = sheets.map((sheet, index) => sheet.name || `Sheet${index + 1}`);
  validateSheetNames(sheetNames);
  validateStyles(sheets);
  const sheetLinks = sheets.map(sheet => prepareHyperlinks(sheet.hyperlinks));
  const layouts = sheets.map(prepareLayout);
  const views = sheets.map(sheet => checkPart<SheetViewPart>(sheet.view, 'sheetView'));
  const pages = sheets.map(sheet => checkPart<PageSetupPart>(sheet.pageSetup, 'pageSetup'));
  const protections = sheets.map(
    sheet => checkPart<SheetProtectionPart>(sheet.protection, 'sheetProtection')?.xml ?? ''
  );
  const definedNames = [
    ...filterDatabaseNames(
      sheetNames,
      sheets.map(sheet => sheet.autoFilter)
    ),
    ...printDefinedNames(sheetNames, pages),
    ...(checkPart<DefinedNamesPart>(options.definedNames, 'definedNames')?.resolve(sheetNames) ??
      []),
  ];
  const styleManager = new StyleManager();
  const rules = sheets.map(
    sheet => checkPart<SheetRulesPart>(sheet.rules, 'sheetRules')?.xml(styleManager) ?? ''
  );
  const pending: Uint8Array[] = [];

  const zip = new Zip((err, chunk) => {
    if (err) throw err;
    if (chunk) pending.push(chunk);
  });

  function* drain(): Generator<Uint8Array> {
    while (pending.length > 0) {
      yield pending.shift()!;
    }
  }

  const addStaticEntry = (path: string, content: string): void => {
    const entry = new ZipDeflate(path, { level: 6 });
    zip.add(entry);
    entry.push(strToU8(content), true);
  };

  const counters = newPackageCounters();
  const attachments = sheets.map(sheet =>
    prepareAttachments(
      counters,
      {
        images: sheet.images,
        notes: sheet.notes,
        tables: sheet.tables,
        mergeCells: sheet.mergeCells,
        options: { autoFilter: sheet.autoFilter },
      },
      undefined,
      true
    )
  );
  addStaticEntry(
    '[Content_Types].xml',
    generateContentTypesXml(sheets.length, false, attachmentContentTypes(attachments))
  );
  const addPart = (path: string, content: string | Uint8Array): void => {
    if (typeof content === 'string') {
      addStaticEntry(path, content);
    } else {
      const media = new ZipPassThrough(path);
      zip.add(media);
      media.push(content, true);
    }
  };
  for (const attachment of attachments.flat()) {
    for (const [path, content] of attachment.parts) addPart(path, content);
  }
  addStaticEntry('_rels/.rels', generateRootRelsXml());
  addStaticEntry('xl/_rels/workbook.xml.rels', generateWorkbookRelsXml(sheets.length, false));
  addStaticEntry(
    'xl/workbook.xml',
    generateWorkbookXml(
      sheetNames,
      definedNames,
      [],
      checkPart<WorkbookProtectionPart>(options.protection, 'workbookProtection')?.xml
    )
  );
  yield* drain();

  for (let sheetIndex = 0; sheetIndex < sheets.length; sheetIndex++) {
    const sheet = sheets[sheetIndex];
    const links = sheetLinks[sheetIndex];
    const layout = layouts[sheetIndex];
    const styles = withHyperlinkStyles(sheet.styles, links);
    const relationships = generateSheetRelationships(links, attachments[sheetIndex]);
    const entry = new ZipDeflate(`xl/worksheets/sheet${sheetIndex + 1}.xml`, { level: 6 });
    zip.add(entry);

    const rowHooks = attachments[sheetIndex].flatMap(attachment => attachment.row ?? []);
    const iterator = rowIterator(sheet.rows);
    const sample = sheet.autoWidth ? await takeRows(iterator, autoWidthRowCount(sheet)) : [];
    const columnWidths =
      sheet.columnWidths ?? (sheet.autoWidth ? calculateColumnWidths(sample) : []);

    const worksheetStart = generateWorksheetStart(
      generateSheetViewsXml(
        hasFrozenSplit(sheet.freezePane) ? sheet.freezePane : undefined,
        views[sheetIndex]?.viewAttributes
      ),
      generateColsXml(columnWidths, layout),
      links,
      {
        sheetPr: sheetPrXml(views[sheetIndex], pages[sheetIndex]),
        usesRelationships: attachments[sheetIndex].length > 0,
        sheetFormatPr: generateSheetFormatPrXml(sheet.rowOutlineLevels, sheet.columnOutlineLevels),
      }
    );
    const pageXml = pages[sheetIndex]?.pageXml;
    entry.push(strToU8(worksheetStart), false);
    yield* drain();

    let batch = '';
    let rowIndex = 0;
    for await (const row of sampleThenRest(sample, iterator)) {
      batch += generateRowXml(
        rowHooks.reduce((cells, hook) => hook(cells, rowIndex), row),
        rowIndex,
        styles,
        styleManager,
        undefined,
        layout.rowAttributes(rowIndex)
      );
      rowIndex++;
      if (batch.length >= ROW_BATCH_CHARACTERS) {
        entry.push(strToU8(batch), false);
        batch = '';
        yield* drain();
      }
    }

    const finished = attachments[sheetIndex].map(attachment => attachment.finishStream?.(rowIndex));
    const trailingRows = new Map<number, CellValue[]>(
      layout.rows.filter(index => index >= rowIndex).map(index => [index, []])
    );
    for (const [index, cells] of finished.flatMap(done => done?.rows ?? [])) {
      trailingRows.set(index, overlay(trailingRows.get(index), cells));
    }
    for (const index of [...trailingRows.keys()].sort((a, b) => a - b)) {
      batch += generateRowXml(
        trailingRows.get(index) as CellValue[],
        index,
        styles,
        styleManager,
        undefined,
        layout.rowAttributes(index)
      );
    }
    if (batch) {
      entry.push(strToU8(batch), false);
      yield* drain();
    }

    const worksheetEnd = generateWorksheetEnd(
      protections[sheetIndex] + generateAutoFilterXml(sheet.autoFilter),
      generateMergeCellsXml(sheet.mergeCells),
      rules[sheetIndex],
      '',
      generateHyperlinksXml(links),
      pageXml,
      relationships.xml
    );
    entry.push(strToU8(worksheetEnd), true);

    if (relationships.rels) {
      addStaticEntry(sheetRelsPath(sheetIndex + 1), relationships.rels);
    }
    for (const [path, content] of finished.flatMap(done => done?.parts ?? [])) {
      addPart(path, content);
    }
    yield* drain();
  }

  addStaticEntry('xl/styles.xml', generateStylesXml(styleManager));
  addStaticEntry(
    'docProps/core.xml',
    generateCorePropsXml(options.creator, options.title, options.subject)
  );
  addStaticEntry('docProps/app.xml', generateAppPropsXml());
  yield* drain();

  zip.end();
  yield* drain();
}

export async function streamToBuffer(
  stream: AsyncGenerator<Uint8Array, void, unknown>
): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  let total = 0;

  for await (const chunk of stream) {
    chunks.push(chunk);
    total += chunk.length;
  }

  const result = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    result.set(chunk, offset);
    offset += chunk.length;
  }

  return result;
}
