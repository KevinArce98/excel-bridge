import { BUILT_IN_NUMBER_FORMATS } from '../core/number-formats';
import { ExcelBridgeError, invalidInput, limitExceeded } from '../core/errors';
import { indexToCoordinate } from '../core/cell-ref';
import { excelSerialToDate, isDate, isDateNumFmtId } from '../core/date-utils';
import { resolvePartPath, toBytes } from '../core/package-paths';
import { resolveLimits } from '../core/reader-limits';
import type { ExcelReaderOptions, ReaderLimitOptions } from '../core/reader-limits';
import { isRowHeight } from '../core/row-height';
import { extractBinaryParts } from '../core/zip-manager';
import type { PartBudget } from '../core/zip-manager';
import type { ParsedBorder } from '../core/borders';
import type { CellStyle } from '../core/types';
import type { ParsedRow, ParsedSheet, ParsedWorkbook } from '../reader';
import {
  BEGIN_BOOK,
  BEGIN_CELL_XFS,
  BEGIN_SHEET_DATA,
  CELL_BLANK,
  CELL_BOOL,
  CELL_ERROR,
  CELL_REAL,
  CELL_RICH_STRING,
  CELL_RK,
  CELL_SHARED_STRING,
  CELL_STRING,
  COLUMN_INFO,
  END_CELL_XFS,
  END_SHEET_DATA,
  ERROR_CODES,
  FORMULA_BOOL,
  FORMULA_ERROR,
  FORMULA_NUMBER,
  FORMULA_STRING,
  MERGE_CELL,
  NUMBER_FORMAT,
  PANE,
  ROW_HEADER,
  SHARED_STRING_ITEM,
  SHEET_ENTRY,
  SHORT_BLANK,
  SHORT_RICH_STRING,
  SHORT_SHARED_STRING,
  WORKBOOK_PROPERTIES,
  XF,
  invalidXlsb,
} from './records';

const WORKBOOK_PART = 'xl/workbook.bin';
const WORKBOOK_RELATIONSHIPS = 'xl/_rels/workbook.bin.rels';
const XML_WORKBOOK_PART = 'xl/workbook.xml';
const LAST_ROW = 1_048_575;
const LAST_COLUMN = 16_383;
const MAX_COLUMN_WIDTH = 255;
const FROZEN_PANE_FLAGS = 0x03;

const VALUE_SIZES = [0, 0, 4, 1, 1, 8, 4, 4, 4, 8, 1, 1];
const RICH_STRING_SIZE = 5;

type CellContent =
  | { type: 'string'; value: string }
  | { type: 'number'; value: number }
  | { type: 'boolean'; value: boolean }
  | { type: 'date'; value: Date }
  | { type: 'error'; value: string };

interface SheetEntry {
  name: string;
  path: string;
  state?: 'hidden' | 'veryHidden';
}

interface Relationship {
  type: string;
  target: string;
}

interface WorkbookContext {
  limits: Required<ReaderLimitOptions>;
  strings: string[];
  numberFormats: (string | undefined)[];
  dateStyles: boolean[];
  date1904: boolean;
  cells: number;
}

let utf16: TextDecoder | undefined;

class RecordReader {
  type = 0;
  start = 0;
  end = 0;
  after = 0;
  private offset = 0;
  private readonly view: DataView;

  constructor(
    private readonly bytes: Uint8Array,
    private readonly part: string
  ) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  next(): boolean {
    const { bytes } = this;
    if (this.offset >= bytes.length) return false;
    let at = this.offset;
    let type = bytes[at++];
    if (type & 0x80) {
      const high = this.headerByte(at++);
      if (high & 0x80) throw invalidXlsb(`${this.part}: a record type is longer than two bytes`);
      type = (type & 0x7f) | (high << 7);
    }
    let size = 0;
    for (let index = 0; ; index++) {
      const byte = this.headerByte(at++);
      size |= (byte & 0x7f) << (7 * index);
      if (!(byte & 0x80)) break;
      if (index === 3) throw invalidXlsb(`${this.part}: a record size is longer than four bytes`);
    }
    if (at + size > bytes.length) {
      throw invalidXlsb(`${this.part}: a record runs past the end of the part`);
    }
    this.type = type;
    this.start = at;
    this.end = at + size;
    this.offset = this.end;
    return true;
  }

  need(size: number): void {
    if (this.end - this.start < size) {
      throw invalidXlsb(`${this.part}: a record of type 0x${this.type.toString(16)} is too short`);
    }
  }

  u8(at: number): number {
    return this.bytes[at];
  }

  u16(at: number): number {
    return this.view.getUint16(at, true);
  }

  u32(at: number): number {
    return this.view.getUint32(at, true);
  }

  f64(at: number): number {
    return this.view.getFloat64(at, true);
  }

  string(at: number, nullable = false): string {
    if (at + 4 > this.end) throw this.stringOverrun();
    const count = this.u32(at);
    this.after = at + 4;
    if (nullable && count === 0xffffffff) return '';
    if (count > (this.end - this.after) / 2) throw this.stringOverrun();
    const start = this.after;
    this.after += count * 2;
    return count === 0
      ? ''
      : (utf16 ??= new TextDecoder('utf-16le')).decode(this.bytes.subarray(start, this.after));
  }

  private headerByte(at: number): number {
    if (at >= this.bytes.length) {
      throw invalidXlsb(`${this.part}: a record header runs past the end of the part`);
    }
    return this.bytes[at];
  }

  private stringOverrun(): ExcelBridgeError {
    return invalidXlsb(`${this.part}: a string runs past the end of its record`);
  }
}

const rkValue = (rk: number, scratch: DataView): number => {
  let value: number;
  if (rk & 2) {
    value = rk >> 2;
  } else {
    scratch.setUint32(0, 0, true);
    scratch.setUint32(4, rk & 0xfffffffc, true);
    value = scratch.getFloat64(0, true);
  }
  return rk & 1 ? value / 100 : value;
};

const REFERENCE = /&(?:#(\d{1,7})|#x([\da-fA-F]{1,6})|(lt|gt|amp|quot|apos));/g;
const NAMED_REFERENCES: Record<string, string> = {
  lt: '<',
  gt: '>',
  amp: '&',
  quot: '"',
  apos: "'",
};

const decodeReference = (
  reference: string,
  decimal?: string,
  hex?: string,
  named?: string
): string => {
  if (named) return NAMED_REFERENCES[named];
  const code = decimal ? Number(decimal) : parseInt(hex as string, 16);
  return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : reference;
};

const RELATIONSHIP_TAG = /<(?:[\w.-]+:)?Relationship\s[^<>]*>/g;
const ID_ATTRIBUTE = /\sId\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const TYPE_ATTRIBUTE = /\sType\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const TARGET_ATTRIBUTE = /\sTarget\s*=\s*(?:"([^"]*)"|'([^']*)')/;

const attributeOf = (tag: string, pattern: RegExp): string => {
  const match = pattern.exec(tag);
  return (match?.[1] ?? match?.[2] ?? '').replace(REFERENCE, decodeReference);
};

const relationshipsOf = (xml: string): Map<string, Relationship> => {
  const relationships = new Map<string, Relationship>();
  for (const [tag] of xml.matchAll(RELATIONSHIP_TAG)) {
    relationships.set(attributeOf(tag, ID_ATTRIBUTE), {
      type: attributeOf(tag, TYPE_ATTRIBUTE),
      target: resolvePartPath('xl', attributeOf(tag, TARGET_ATTRIBUTE)),
    });
  }
  return relationships;
};

const partOfType = (
  relationships: Map<string, Relationship>,
  kind: string,
  fallback: string
): string =>
  [...relationships.values()].find(relationship => relationship.type.endsWith(`/${kind}`))
    ?.target ?? fallback;

const readWorkbook = (
  bytes: Uint8Array,
  relationships: Map<string, Relationship>,
  limits: Required<ReaderLimitOptions>
): { sheets: SheetEntry[]; date1904: boolean } => {
  const records = new RecordReader(bytes, WORKBOOK_PART);
  const firstType = records.next() ? records.type : undefined;
  if (firstType !== BEGIN_BOOK) {
    throw invalidXlsb(`${WORKBOOK_PART} does not start with a BrtBeginBook record`);
  }
  const sheets: SheetEntry[] = [];
  let date1904 = false;
  let sheetCount = 0;
  while (records.next()) {
    const { type, start } = records;
    if (type === WORKBOOK_PROPERTIES) {
      records.need(4);
      date1904 = (records.u32(start) & 1) === 1;
    } else if (type === SHEET_ENTRY) {
      records.need(16);
      sheetCount += 1;
      if (sheetCount > limits.maxSheets) {
        throw limitExceeded(
          'maxSheets',
          limits.maxSheets,
          `Workbook has at least ${sheetCount} sheets`
        );
      }
      const visibility = records.u32(start);
      const tabId = records.u32(start + 4);
      const relationship = relationships.get(records.string(start + 8, true));
      const name = records.string(records.after);
      if (relationship && !relationship.type.endsWith('/worksheet')) continue;
      sheets.push({
        name,
        path: relationship?.target ?? `xl/worksheets/sheet${tabId}.bin`,
        ...(visibility === 1
          ? { state: 'hidden' }
          : visibility === 2
            ? { state: 'veryHidden' }
            : {}),
      });
    }
  }
  return { sheets, date1904 };
};

const readStyles = (bytes: Uint8Array | undefined, path: string) => {
  const formats: Record<number, string> = {};
  const xfFormats: number[] = [];
  if (!bytes) return { formats, xfFormats };
  const records = new RecordReader(bytes, path);
  let inCellXfs = false;
  while (records.next()) {
    const { type, start } = records;
    if (type === BEGIN_CELL_XFS) inCellXfs = true;
    else if (type === END_CELL_XFS) inCellXfs = false;
    else if (type === NUMBER_FORMAT) {
      records.need(6);
      formats[records.u16(start)] = records.string(start + 2);
    } else if (type === XF && inCellXfs) {
      records.need(4);
      xfFormats.push(records.u16(start + 2));
    }
  }
  return { formats, xfFormats };
};

const readSharedStrings = (bytes: Uint8Array | undefined, path: string): string[] => {
  const strings: string[] = [];
  if (!bytes) return strings;
  const records = new RecordReader(bytes, path);
  while (records.next()) {
    if (records.type !== SHARED_STRING_ITEM) continue;
    records.need(5);
    strings.push(records.string(records.start + 1));
  }
  return strings;
};

const cellKind = (type: number): number | undefined => {
  if (type >= CELL_BLANK && type <= FORMULA_ERROR) return type;
  if (type === CELL_RICH_STRING) return type;
  if (type >= SHORT_BLANK && type <= SHORT_SHARED_STRING) return type - SHORT_BLANK + CELL_BLANK;
  return type === SHORT_RICH_STRING ? CELL_RICH_STRING : undefined;
};

const isShortCell = (type: number): boolean =>
  (type >= SHORT_BLANK && type <= SHORT_SHARED_STRING) || type === SHORT_RICH_STRING;

const readSheet = (context: WorkbookContext, bytes: Uint8Array, entry: SheetEntry): ParsedSheet => {
  const { limits } = context;
  const records = new RecordReader(bytes, entry.path);
  const scratch = new DataView(new ArrayBuffer(8));
  const data: ParsedRow[] = [];
  const styles: Record<string, CellStyle<ParsedBorder>> = {};
  const mergeCells: string[] = [];
  const rowHeights: Record<number, number> = {};
  const rowOutlineLevels: Record<number, number> = {};
  const hiddenRows = new Set<number>();
  const columnWidths: number[] = [];
  const columnOutlineLevels: Record<number, number> = {};
  const hiddenColumns = new Set<number>();
  let hasColumnInfo = false;
  let lastColumnInfo = -1;
  let freezePane: { row?: number; col?: number } | undefined;
  let paneSeen = false;
  let inSheetData = false;
  let row = -1;
  let column = -1;

  const place = (xf: number, content: CellContent) => {
    const cells = (data[row] ??= []);
    if (column >= cells.length) {
      context.cells += column + 1 - cells.length;
      if (context.cells > limits.maxCells) {
        throw limitExceeded(
          'maxCells',
          limits.maxCells,
          `Workbook has at least ${context.cells} cells, counting the empty cells that pad rows`
        );
      }
    }
    cells[column] = {
      coordinate: indexToCoordinate(row, column),
      rowIndex: row,
      columnIndex: column,
      ...content,
    };
    const numberFormat = context.numberFormats[xf];
    if (numberFormat) styles[`${row}-${column}`] = { numberFormat };
  };

  const numberContent = (value: number, xf: number): CellContent => {
    if (!Number.isFinite(value)) return { type: 'error', value: '#NUM!' };
    if (context.dateStyles[xf]) {
      const date = excelSerialToDate(value, context.date1904);
      if (isDate(date)) return { type: 'date', value: date };
    }
    return { type: 'number', value };
  };

  const errorContent = (code: number): CellContent => ({
    type: 'error',
    value: ERROR_CODES[code] ?? '#N/A',
  });

  const readCell = (type: number, kind: number) => {
    if (row < 0) throw invalidXlsb(`${entry.path}: a cell comes before its row header`);
    const short = isShortCell(type);
    const header = short ? 4 : 8;
    records.need(header + (kind === CELL_RICH_STRING ? RICH_STRING_SIZE : VALUE_SIZES[kind]));
    const { start } = records;
    column = short ? column + 1 : records.u32(start);
    if (column > LAST_COLUMN) {
      throw invalidXlsb(
        `${entry.path}: a cell in column ${column + 1} is outside the grid of ${LAST_COLUMN + 1} columns`
      );
    }
    const styleAt = start + header - 4;
    const xf = records.u16(styleAt) | (records.u8(styleAt + 2) << 16);
    const at = start + header;
    switch (kind) {
      case CELL_RK:
        place(xf, numberContent(rkValue(records.u32(at), scratch), xf));
        break;
      case CELL_REAL:
      case FORMULA_NUMBER:
        place(xf, numberContent(records.f64(at), xf));
        break;
      case CELL_ERROR:
      case FORMULA_ERROR:
        place(xf, errorContent(records.u8(at)));
        break;
      case CELL_BOOL:
      case FORMULA_BOOL:
        place(xf, { type: 'boolean', value: records.u8(at) !== 0 });
        break;
      case CELL_STRING:
      case FORMULA_STRING:
        place(xf, { type: 'string', value: records.string(at) });
        break;
      case CELL_SHARED_STRING:
        place(xf, { type: 'string', value: context.strings[records.u32(at)] ?? '' });
        break;
      case CELL_RICH_STRING:
        place(xf, { type: 'string', value: records.string(at + 1) });
        break;
    }
  };

  const readRowHeader = () => {
    records.need(12);
    const { start } = records;
    row = records.u32(start);
    column = -1;
    if (row > LAST_ROW) {
      throw invalidXlsb(
        `${entry.path}: row ${row + 1} is outside the grid of ${LAST_ROW + 1} rows`
      );
    }
    const height = records.u16(start + 8) / 20;
    const flags = records.u8(start + 11);
    if (flags & 0x07) rowOutlineLevels[row] = flags & 0x07;
    if (flags & 0x10) hiddenRows.add(row);
    if (flags & 0x20 && isRowHeight(height)) rowHeights[row] = height;
  };

  const readColumnInfo = () => {
    records.need(18);
    hasColumnInfo = true;
    const { start } = records;
    const firstColumn = Math.max(records.u32(start), lastColumnInfo + 1);
    const lastColumn = Math.min(records.u32(start + 4), LAST_COLUMN);
    if (firstColumn > lastColumn) return;
    lastColumnInfo = lastColumn;
    const width = records.u32(start + 8) / 256;
    const flags = records.u16(start + 16);
    const outlineLevel = (flags >> 8) & 0x07;
    const keepsWidth = width <= MAX_COLUMN_WIDTH && (outlineLevel === 0 || (flags & 2) !== 0);
    for (let index = firstColumn; index <= lastColumn; index++) {
      if (keepsWidth) columnWidths[index] = width;
      if (flags & 1) hiddenColumns.add(index);
      if (outlineLevel > 0) columnOutlineLevels[index] = outlineLevel;
    }
  };

  const readMergeCell = () => {
    records.need(16);
    const { start } = records;
    const [firstRow, lastRow, firstColumn, lastColumn] = [0, 4, 8, 12].map(shift =>
      records.u32(start + shift)
    );
    if (
      firstRow <= lastRow &&
      firstColumn <= lastColumn &&
      lastRow <= LAST_ROW &&
      lastColumn <= LAST_COLUMN
    ) {
      mergeCells.push(
        `${indexToCoordinate(firstRow, firstColumn)}:${indexToCoordinate(lastRow, lastColumn)}`
      );
    }
  };

  const readPane = () => {
    records.need(29);
    paneSeen = true;
    const { start } = records;
    if (!(records.u8(start + 28) & FROZEN_PANE_FLAGS)) return;
    const columns = records.f64(start);
    const rows = records.f64(start + 8);
    const inGrid = (value: number, last: number) =>
      Number.isInteger(value) && value > 0 && value <= last;
    const pane = {
      ...(inGrid(rows, LAST_ROW) ? { row: rows } : {}),
      ...(inGrid(columns, LAST_COLUMN) ? { col: columns } : {}),
    };
    if (pane.row !== undefined || pane.col !== undefined) freezePane = pane;
  };

  while (records.next()) {
    const { type } = records;
    if (type === BEGIN_SHEET_DATA) inSheetData = true;
    else if (type === END_SHEET_DATA) inSheetData = false;
    else if (inSheetData && type === ROW_HEADER) readRowHeader();
    else if (inSheetData && cellKind(type) !== undefined) readCell(type, cellKind(type) as number);
    else if (type === COLUMN_INFO) readColumnInfo();
    else if (type === MERGE_CELL) readMergeCell();
    else if (type === PANE && !paneSeen) readPane();
  }

  data.forEach((cells, rowIndex) => {
    for (let columnIndex = 0; columnIndex < cells.length; columnIndex++) {
      cells[columnIndex] ??= {
        coordinate: indexToCoordinate(rowIndex, columnIndex),
        rowIndex,
        columnIndex,
        type: 'empty',
        value: null,
      };
    }
  });

  const sorted = (indexes: Set<number>) => [...indexes].sort((a, b) => a - b);

  return {
    name: entry.name,
    ...(entry.state ? { state: entry.state } : {}),
    data,
    validations: [],
    ...(Object.keys(styles).length > 0 ? { styles } : {}),
    ...(mergeCells.length > 0 ? { mergeCells } : {}),
    ...(freezePane ? { freezePane } : {}),
    ...(hasColumnInfo ? { columnWidths } : {}),
    ...(hiddenColumns.size > 0 ? { hiddenColumns: sorted(hiddenColumns) } : {}),
    ...(Object.keys(columnOutlineLevels).length > 0 ? { columnOutlineLevels } : {}),
    ...(Object.keys(rowHeights).length > 0 ? { rowHeights } : {}),
    ...(hiddenRows.size > 0 ? { hiddenRows: sorted(hiddenRows) } : {}),
    ...(Object.keys(rowOutlineLevels).length > 0 ? { rowOutlineLevels } : {}),
  };
};

const failureCode = (error: unknown) =>
  error instanceof ExcelBridgeError && error.code !== 'INVALID_INPUT' ? error.code : 'INVALID_FILE';

export const parseXlsb = (
  input: Uint8Array | ArrayBuffer,
  options?: ExcelReaderOptions
): ParsedWorkbook => {
  const bytes = toBytes(input, '.xlsb');
  const limits = resolveLimits(options);
  try {
    const budget: PartBudget = { ...limits, total: 0 };
    let hasXmlWorkbook = false;
    const packageParts = extractBinaryParts(
      bytes,
      path => {
        if (path === XML_WORKBOOK_PART) hasXmlWorkbook = true;
        return path === WORKBOOK_PART || path === WORKBOOK_RELATIONSHIPS;
      },
      budget
    );
    const workbookBytes = packageParts[WORKBOOK_PART];
    if (!workbookBytes) {
      throw invalidXlsb(
        hasXmlWorkbook
          ? 'The file is an .xlsx workbook, not an .xlsb. Read it with parseExcel'
          : `The file has no ${WORKBOOK_PART}`
      );
    }
    const relationshipsBytes = packageParts[WORKBOOK_RELATIONSHIPS];
    const relationships = relationshipsOf(
      relationshipsBytes ? new TextDecoder().decode(relationshipsBytes) : ''
    );
    const { sheets: entries, date1904 } = readWorkbook(workbookBytes, relationships, limits);
    const stylesPath = partOfType(relationships, 'styles', 'xl/styles.bin');
    const stringsPath = partOfType(relationships, 'sharedStrings', 'xl/sharedStrings.bin');
    const wanted = new Set([stylesPath, stringsPath, ...entries.map(entry => entry.path)]);
    const parts = extractBinaryParts(bytes, path => wanted.has(path), budget);

    const { formats, xfFormats } = readStyles(parts[stylesPath], stylesPath);
    const context: WorkbookContext = {
      limits,
      strings: readSharedStrings(parts[stringsPath], stringsPath),
      numberFormats: xfFormats.map(format => formats[format] ?? BUILT_IN_NUMBER_FORMATS[format]),
      dateStyles: xfFormats.map(format => isDateNumFmtId(format, formats)),
      date1904,
      cells: 0,
    };
    const sheets = entries.map(entry => {
      const sheetBytes = parts[entry.path];
      if (!sheetBytes) {
        throw invalidXlsb(
          `Sheet "${entry.name}" points at ${entry.path}, which is not in the file`
        );
      }
      return readSheet(context, sheetBytes, entry);
    });
    return { sheets, ...(date1904 ? { date1904: true } : {}), metadata: {} };
  } catch (error) {
    throw new ExcelBridgeError(
      failureCode(error),
      `Failed to parse .xlsb file: ${error instanceof Error ? error.message : 'Unknown error'}`,
      { cause: error, limit: error instanceof ExcelBridgeError ? error.limit : undefined }
    );
  }
};

export const parseXlsbFromFile = async (
  file: Blob,
  options?: ExcelReaderOptions
): Promise<ParsedWorkbook> => {
  if (typeof (file as Partial<Blob> | null)?.arrayBuffer !== 'function') {
    throw invalidInput('Expected a Blob or a File with the .xlsb bytes');
  }
  return parseXlsb(await file.arrayBuffer(), options);
};
