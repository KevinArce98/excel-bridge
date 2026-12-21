import { strToU8, zipSync } from 'fflate';
import { ExcelBridgeError, invalidInput } from '../core/errors';
import { isExcelErrorValue, isRichText, splitCell } from '../core/cells';
import { indexToCoordinate, parseRange } from '../core/cell-ref';
import type { CellRange } from '../core/cell-ref';
import {
  calculateColumnWidths,
  checkColumnWidth,
  DEFAULT_COLUMN_WIDTH,
} from '../core/column-width';
import {
  dateToExcelSerial,
  isDate,
  validateCellValue,
  validateColIndex,
  validateRowIndex,
} from '../core/date-utils';
import { rowIndexes } from '../core/rows';
import { prepareLayout } from '../core/sheet-layout';
import { validateSheetNames } from '../core/sheet-name';
import { checkNumber } from '../core/sheet-setup';
import { normalizeColor } from '../core/style-manager';
import { escapeXml } from '../core/xml-escape';
import type { CellStyle, CellValue, RichTextCell } from '../core/types';
import type { ExcelData } from '../writer';
import { ByteWriter, stringSize } from './bytes';
import { XlsbStyles } from './styles';
import {
  BEGIN_BOOK,
  BEGIN_BOOK_VIEWS,
  BEGIN_COLUMN_INFOS,
  BEGIN_MERGE_CELLS,
  BEGIN_SHARED_STRINGS,
  BEGIN_SHEET,
  BEGIN_SHEET_DATA,
  BEGIN_SHEET_LIST,
  BEGIN_SHEET_VIEW,
  BEGIN_SHEET_VIEWS,
  BINARY_WORKBOOK_CONTENT_TYPE,
  BOOK_VIEW,
  CELL_BLANK,
  CELL_BOOL,
  CELL_ERROR,
  CELL_REAL,
  CELL_RK,
  CELL_SHARED_STRING,
  COLUMN_INFO,
  END_BOOK,
  END_BOOK_VIEWS,
  END_COLUMN_INFOS,
  END_MERGE_CELLS,
  END_SHARED_STRINGS,
  END_SHEET,
  END_SHEET_DATA,
  END_SHEET_LIST,
  END_SHEET_VIEW,
  END_SHEET_VIEWS,
  FILE_VERSION,
  MERGE_CELL,
  PANE,
  ROW_HEADER,
  SHARED_STRING_ITEM,
  SHEET_DIMENSION,
  SHEET_ENTRY,
  WORKBOOK_PROPERTIES,
} from './records';

export interface XlsbWriterOptions {
  creator?: string;
  title?: string;
  subject?: string;
}

interface CellRecord {
  column: number;
  xf: number;
  kind: number;
  value: number;
}

const XLSB_MIME_TYPE = 'application/vnd.ms-excel.sheet.binary.macroEnabled.12';
const PACKAGE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOCUMENT_RELATIONSHIPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const APPLICATION = 'excel-bridge';
const APPLICATION_VERSION = '1';
const CODE_NAME = 'ThisWorkbook';
const DEFAULT_ROW_TWIPS = 300;
const HIDDEN_ROW = 0x10;
const CUSTOM_HEIGHT = 0x20;
const COLUMN_BLOCK = 1024;
const RK_LIMIT = 536_870_912;
const SHEET_VIEW_FLAGS = 0x039c;
const SELECTED_SHEET = 0x0040;
const DEFAULT_GRID_COLOR = 64;
const FULL_ZOOM = 100;
const FROZEN_PANE = 0x03;
const BOOK_VIEW_FLAGS = 0x78;
const WINDOW = { width: 22260, height: 12645, tabRatio: 600 };
const PANE_POSITIONS = { bottomRight: 0, topRight: 1, bottomLeft: 2 };
const UNSUPPORTED_PARTS = [
  'validations',
  'conditionalFormats',
  'hyperlinks',
  'images',
  'charts',
  'notes',
  'threadedComments',
  'tables',
  'pivotTables',
] as const;
const UNSUPPORTED_OPTIONS = [
  'autoFilter',
  'view',
  'pageSetup',
  'protection',
  'rowOutlineLevels',
  'columnOutlineLevels',
] as const;

const ERROR_VALUES: Record<string, number> = {
  '#NULL!': 0x00,
  '#DIV/0!': 0x07,
  '#VALUE!': 0x0f,
  '#REF!': 0x17,
  '#NAME?': 0x1d,
  '#NUM!': 0x24,
  '#N/A': 0x2a,
};

class SharedStrings {
  total = 0;
  private readonly ids = new Map<string, number>();

  id(text: string): number {
    this.total += 1;
    let id = this.ids.get(text);
    if (id === undefined) {
      id = this.ids.size;
      this.ids.set(text, id);
    }
    return id;
  }

  get size(): number {
    return this.ids.size;
  }

  write(): Uint8Array {
    const writer = new ByteWriter()
      .record(BEGIN_SHARED_STRINGS, 8)
      .u32(this.total)
      .u32(this.ids.size);
    for (const text of this.ids.keys()) {
      writer
        .record(SHARED_STRING_ITEM, 1 + stringSize(text))
        .u8(0)
        .string(text);
    }
    return writer.record(END_SHARED_STRINGS).bytes();
  }
}

const isEmptyOption = (value: unknown): boolean =>
  value === undefined ||
  (typeof value === 'object' &&
    value !== null &&
    !('kind' in value) &&
    Object.keys(value).length === 0);

const checkSupported = (sheet: ExcelData, name: string): void => {
  const unsupported = [
    ...UNSUPPORTED_PARTS.filter(part => (sheet[part]?.length ?? 0) > 0),
    ...UNSUPPORTED_OPTIONS.filter(option => !isEmptyOption(sheet.options?.[option])),
  ];
  if (unsupported.length > 0) {
    throw invalidInput(
      `Sheet "${name}" uses ${unsupported.join(', ')}, which an .xlsb file from excel-bridge does not store. Write an .xlsx with ExcelWriter instead`
    );
  }
};

const richTextOf = ({ richText }: RichTextCell, ref: string): string => {
  if (!Array.isArray(richText) || richText.length === 0) {
    throw invalidInput(`Cell ${ref} needs at least one richText run`);
  }
  return richText
    .map(run => {
      if (typeof run?.text !== 'string') {
        throw invalidInput(`Each richText run in cell ${ref} needs text`);
      }
      if (run.color) normalizeColor(run.color);
      if (run.fontSize !== undefined) checkNumber('Font size', run.fontSize, 1, 409, false);
      return run.text;
    })
    .join('');
};

const numberRecord = (column: number, xf: number, value: number): CellRecord =>
  Number.isInteger(value) && value >= -RK_LIMIT && value < RK_LIMIT && !Object.is(value, -0)
    ? { column, xf, kind: CELL_RK, value: (value << 2) | 2 }
    : { column, xf, kind: CELL_REAL, value };

const cellRecord = (
  cellValue: CellValue,
  row: number,
  column: number,
  cellStyle: CellStyle | undefined,
  styles: XlsbStyles,
  strings: SharedStrings
): CellRecord | undefined => {
  validateColIndex(column);
  if (typeof cellValue === 'number' && Number.isFinite(cellValue) && !cellStyle) {
    return numberRecord(column, 0, cellValue);
  }
  const ref = indexToCoordinate(row, column);
  const { formula, value } = splitCell(cellValue);
  if (formula === '') throw invalidInput(`Cell ${ref} needs a formula`);
  if (value instanceof Date && !isDate(value)) {
    throw invalidInput(`Cell ${ref} holds an invalid Date`);
  }
  const xf = isDate(value)
    ? styles.dateStyleId(cellStyle)
    : cellStyle
      ? styles.styleId(cellStyle)
      : 0;
  if (value === null || value === undefined) {
    return xf ? { column, xf, kind: CELL_BLANK, value: 0 } : undefined;
  }
  if (isDate(value)) return numberRecord(column, xf, dateToExcelSerial(value));
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      throw invalidInput(`Cell ${ref} holds ${value}, which a worksheet cannot store`);
    }
    return numberRecord(column, xf, value);
  }
  if (typeof value === 'boolean') return { column, xf, kind: CELL_BOOL, value: value ? 1 : 0 };
  let text: string;
  if (typeof value === 'object') {
    if ('error' in value) {
      if (!isExcelErrorValue(value.error)) {
        throw invalidInput(`Cell ${ref} holds ${value.error}, which a worksheet cannot store`);
      }
      return { column, xf, kind: CELL_ERROR, value: ERROR_VALUES[value.error] };
    }
    if (!isRichText(value) || formula !== undefined) {
      throw invalidInput(`Cell ${ref} needs a string formula or text`);
    }
    text = richTextOf(value, ref);
  } else {
    text = String(value);
  }
  validateCellValue(text);
  return { column, xf, kind: CELL_SHARED_STRING, value: strings.id(text) };
};

const writeCell = (writer: ByteWriter, { column, xf, kind, value }: CellRecord): void => {
  const size = kind === CELL_REAL ? 16 : kind === CELL_BOOL || kind === CELL_ERROR ? 9 : 12;
  writer
    .record(kind, kind === CELL_BLANK ? 8 : size)
    .u32(column)
    .u16(xf & 0xffff)
    .u8(xf >>> 16)
    .u8(0);
  if (kind === CELL_REAL) writer.f64(value);
  else if (kind === CELL_BOOL || kind === CELL_ERROR) writer.u8(value);
  else if (kind !== CELL_BLANK) writer.u32(value);
};

const columnSpans = (cells: CellRecord[]): number[] => {
  const spans: number[] = [];
  for (const { column } of cells) {
    const last = spans.length - 1;
    if (last > 0 && Math.floor(spans[last] / COLUMN_BLOCK) === Math.floor(column / COLUMN_BLOCK)) {
      spans[last] = column;
    } else {
      spans.push(column, column);
    }
  }
  return spans;
};

const overlaps = (a: CellRange, b: CellRange): boolean =>
  a.start.row <= b.end.row &&
  b.start.row <= a.end.row &&
  a.start.col <= b.end.col &&
  b.start.col <= a.end.col;

const mergedRanges = (ranges: string[] = []): CellRange[] => {
  const parsed = ranges.map(range => parseRange(range));
  parsed.forEach((range, index) => {
    for (let other = 0; other < index; other++) {
      if (overlaps(range, parsed[other])) {
        throw invalidInput(`Merged ranges ${ranges[other]} and ${ranges[index]} overlap`);
      }
    }
  });
  return parsed;
};

const columnInfos = (sheet: ExcelData, hiddenColumns: Set<number>) => {
  const { columnWidths, autoWidth } = sheet.options ?? {};
  const widths = columnWidths ?? (autoWidth ? calculateColumnWidths(sheet.data) : []);
  const columns: number[] = [];
  const custom = new Set<number>();
  widths.forEach((width, index) => {
    if (width === undefined || width === null) return;
    columns[index] = checkColumnWidth(width, index);
    custom.add(index);
  });
  hiddenColumns.forEach(index => {
    if (columns[index] === undefined) {
      columns[index] = DEFAULT_COLUMN_WIDTH;
      custom.add(index);
    }
  });
  const runs: Array<[first: number, last: number, width: number, flags: number]> = [];
  columns.forEach((width, index) => {
    const flags = (hiddenColumns.has(index) ? 1 : 0) | (custom.has(index) ? 2 : 0);
    const coldx = Math.round(width * 256);
    const previous = runs[runs.length - 1];
    if (previous && previous[1] === index - 1 && previous[2] === coldx && previous[3] === flags) {
      previous[1] = index;
    } else {
      runs.push([index, index, coldx, flags]);
    }
  });
  return runs;
};

const writeSheet = (
  sheet: ExcelData,
  name: string,
  selected: boolean,
  styles: XlsbStyles,
  strings: SharedStrings
): Uint8Array => {
  checkSupported(sheet, name);
  const options = sheet.options ?? {};
  const layout = prepareLayout(options);
  const rowHeights = options.rowHeights ?? {};
  const hiddenRows = new Set(options.hiddenRows ?? []);
  const sheetStyles = sheet.styles ?? {};
  const data = sheet.data;
  const rows = [...new Set([...rowIndexes(data), ...layout.rows])].sort((a, b) => a - b);
  const merges = mergedRanges(sheet.mergeCells);
  const columns = columnInfos(sheet, layout.hiddenColumns);
  const { row: frozenRows = 0, col: frozenColumns = 0 } = options.freezePane ?? {};
  validateRowIndex(frozenRows);
  validateColIndex(frozenColumns);

  const body = new ByteWriter().record(BEGIN_SHEET_DATA);
  const used = { firstRow: Infinity, lastRow: 0, firstColumn: Infinity, lastColumn: 0 };
  for (const row of rows) {
    validateRowIndex(row);
    const cells: CellRecord[] = [];
    (data[row] ?? []).forEach((value, column) => {
      const record = cellRecord(
        value,
        row,
        column,
        sheetStyles[`${row}-${column}`],
        styles,
        strings
      );
      if (record) cells.push(record);
    });
    const height = rowHeights[row];
    const hidden = hiddenRows.has(row);
    if (cells.length === 0 && !height && !hidden) continue;
    if (cells.length > 0) {
      used.firstRow = Math.min(used.firstRow, row);
      used.lastRow = row;
      used.firstColumn = Math.min(used.firstColumn, cells[0].column);
      used.lastColumn = Math.max(used.lastColumn, cells[cells.length - 1].column);
    }
    const spans = columnSpans(cells);
    body
      .record(ROW_HEADER, 17 + spans.length * 4)
      .u32(row)
      .u32(0)
      .u16(height ? Math.round(height * 20) : DEFAULT_ROW_TWIPS)
      .u8(0)
      .u8((hidden ? HIDDEN_ROW : 0) | (height ? CUSTOM_HEIGHT : 0))
      .u8(0)
      .u32(spans.length / 2);
    for (const column of spans) body.u32(column);
    for (const cell of cells) writeCell(body, cell);
  }
  body.record(END_SHEET_DATA);

  const writer = new ByteWriter().record(BEGIN_SHEET);
  const empty = used.firstRow === Infinity;
  writer
    .record(SHEET_DIMENSION, 16)
    .u32(empty ? 0 : used.firstRow)
    .u32(used.lastRow)
    .u32(empty ? 0 : used.firstColumn)
    .u32(used.lastColumn);
  writer
    .record(BEGIN_SHEET_VIEWS)
    .record(BEGIN_SHEET_VIEW, 30)
    .u16(SHEET_VIEW_FLAGS | (selected ? SELECTED_SHEET : 0))
    .u32(0)
    .u32(0)
    .u32(0)
    .u8(DEFAULT_GRID_COLOR)
    .u8(0)
    .u16(0)
    .u16(FULL_ZOOM)
    .u16(0)
    .u16(0)
    .u16(0)
    .u32(0);
  if (frozenRows > 0 || frozenColumns > 0) {
    writer
      .record(PANE, 29)
      .f64(frozenColumns)
      .f64(frozenRows)
      .u32(frozenRows)
      .u32(frozenColumns)
      .u32(
        frozenRows > 0 && frozenColumns > 0
          ? PANE_POSITIONS.bottomRight
          : frozenRows > 0
            ? PANE_POSITIONS.bottomLeft
            : PANE_POSITIONS.topRight
      )
      .u8(FROZEN_PANE);
  }
  writer.record(END_SHEET_VIEW).record(END_SHEET_VIEWS);
  if (columns.length > 0) {
    writer.record(BEGIN_COLUMN_INFOS);
    for (const [first, last, coldx, flags] of columns) {
      writer.record(COLUMN_INFO, 18).u32(first).u32(last).u32(coldx).u32(0).u16(flags);
    }
    writer.record(END_COLUMN_INFOS);
  }
  const bytes = writer.bytes();
  const sheetData = body.bytes();
  const tail = new ByteWriter();
  if (merges.length > 0) {
    tail.record(BEGIN_MERGE_CELLS, 4).u32(merges.length);
    for (const { start, end } of merges) {
      tail.record(MERGE_CELL, 16).u32(start.row).u32(end.row).u32(start.col).u32(end.col);
    }
    tail.record(END_MERGE_CELLS);
  }
  tail.record(END_SHEET);
  return concat([bytes, sheetData, tail.bytes()]);
};

const concat = (parts: Uint8Array[]): Uint8Array => {
  const output = new Uint8Array(parts.reduce((total, part) => total + part.length, 0));
  let offset = 0;
  for (const part of parts) {
    output.set(part, offset);
    offset += part.length;
  }
  return output;
};

const writeWorkbook = (names: string[], states: string[], activeTab: number): Uint8Array => {
  const writer = new ByteWriter().record(BEGIN_BOOK);
  writer
    .record(FILE_VERSION, 16 + stringSize(APPLICATION) + 3 * stringSize(APPLICATION_VERSION))
    .zeros(16)
    .string(APPLICATION)
    .string(APPLICATION_VERSION)
    .string(APPLICATION_VERSION)
    .string(APPLICATION_VERSION);
  writer
    .record(WORKBOOK_PROPERTIES, 8 + stringSize(CODE_NAME))
    .u32(0)
    .u32(0)
    .string(CODE_NAME);
  writer
    .record(BEGIN_BOOK_VIEWS)
    .record(BOOK_VIEW, 29)
    .u32(0)
    .u32(0)
    .u32(WINDOW.width)
    .u32(WINDOW.height)
    .u32(WINDOW.tabRatio)
    .u32(activeTab)
    .u32(activeTab)
    .u8(BOOK_VIEW_FLAGS)
    .record(END_BOOK_VIEWS);
  writer.record(BEGIN_SHEET_LIST);
  names.forEach((name, index) => {
    const relationshipId = `rId${index + 1}`;
    writer
      .record(SHEET_ENTRY, 8 + stringSize(relationshipId) + stringSize(name))
      .u32(states[index] === 'hidden' ? 1 : states[index] === 'veryHidden' ? 2 : 0)
      .u32(index + 1)
      .string(relationshipId)
      .string(name);
  });
  return writer.record(END_SHEET_LIST).record(END_BOOK).bytes();
};

const contentTypesXml = (sheetCount: number, hasStrings: boolean): string =>
  `${XML_DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
  `<Default Extension="bin" ContentType="${BINARY_WORKBOOK_CONTENT_TYPE}"/>` +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  Array.from(
    { length: sheetCount },
    (_, index) =>
      `<Override PartName="/xl/worksheets/sheet${index + 1}.bin" ContentType="application/vnd.ms-excel.worksheet"/>`
  ).join('') +
  '<Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/>' +
  (hasStrings
    ? '<Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>'
    : '') +
  '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
  '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
  '</Types>';

const relationshipsXml = (relationships: Array<[type: string, target: string]>): string =>
  `${XML_DECLARATION}<Relationships xmlns="${PACKAGE_RELATIONSHIPS}">` +
  relationships
    .map(
      ([type, target], index) =>
        `<Relationship Id="rId${index + 1}" Type="${type}" Target="${target}"/>`
    )
    .join('') +
  '</Relationships>';

const corePropertiesXml = ({
  creator = 'Excel Bridge',
  title,
  subject,
}: XlsbWriterOptions): string => {
  const now = new Date().toISOString();
  return (
    `${XML_DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:creator>${escapeXml(creator)}</dc:creator><cp:lastModifiedBy>${escapeXml(creator)}</cp:lastModifiedBy>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>` +
    (title ? `<dc:title>${escapeXml(title)}</dc:title>` : '') +
    (subject ? `<dc:subject>${escapeXml(subject)}</dc:subject>` : '') +
    '</cp:coreProperties>'
  );
};

const appPropertiesXml = (): string =>
  `${XML_DECLARATION}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Excel Bridge</Application></Properties>`;

export const createXlsbBuffer = (
  sheets: ExcelData[],
  options: XlsbWriterOptions = {}
): Uint8Array => {
  if (!Array.isArray(sheets)) throw invalidInput('Expected an array of sheets');
  const names = sheets.map((sheet, index) => sheet?.options?.name || `Sheet${index + 1}`);
  validateSheetNames(names);
  const states = sheets.map(sheet => sheet.options?.state ?? 'visible');
  const activeTab = states.indexOf('visible');
  if (activeTab < 0) throw invalidInput('At least one sheet must be visible');
  sheets.forEach(sheet => {
    if (!Array.isArray(sheet.data)) throw invalidInput('Each sheet needs a data array');
  });

  const styles = new XlsbStyles();
  const strings = new SharedStrings();
  const sheetParts = sheets.map((sheet, index) =>
    writeSheet(sheet, names[index], index === activeTab, styles, strings)
  );
  const hasStrings = strings.size > 0;

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': strToU8(contentTypesXml(sheets.length, hasStrings)),
    '_rels/.rels': strToU8(
      relationshipsXml([
        [`${DOCUMENT_RELATIONSHIPS}/officeDocument`, 'xl/workbook.bin'],
        [`${PACKAGE_RELATIONSHIPS}/metadata/core-properties`, 'docProps/core.xml'],
        [`${DOCUMENT_RELATIONSHIPS}/extended-properties`, 'docProps/app.xml'],
      ])
    ),
    'docProps/core.xml': strToU8(corePropertiesXml(options)),
    'docProps/app.xml': strToU8(appPropertiesXml()),
    'xl/workbook.bin': writeWorkbook(names, states, activeTab),
    'xl/_rels/workbook.bin.rels': strToU8(
      relationshipsXml([
        ...sheetParts.map((_, index): [string, string] => [
          `${DOCUMENT_RELATIONSHIPS}/worksheet`,
          `worksheets/sheet${index + 1}.bin`,
        ]),
        [`${DOCUMENT_RELATIONSHIPS}/styles`, 'styles.bin'],
        ...(hasStrings
          ? [[`${DOCUMENT_RELATIONSHIPS}/sharedStrings`, 'sharedStrings.bin'] as [string, string]]
          : []),
      ])
    ),
    'xl/styles.bin': styles.write(),
  };
  sheetParts.forEach((part, index) => {
    files[`xl/worksheets/sheet${index + 1}.bin`] = part;
  });
  if (hasStrings) files['xl/sharedStrings.bin'] = strings.write();
  return new Uint8Array(zipSync(files, { level: 6 }));
};

export const createXlsb = (sheets: ExcelData[], options?: XlsbWriterOptions): Blob => {
  if (typeof Blob === 'undefined') {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'Blob is not available in this environment. Use createXlsbBuffer() in Node.js'
    );
  }
  return new Blob([createXlsbBuffer(sheets, options) as BlobPart], { type: XLSB_MIME_TYPE });
};
