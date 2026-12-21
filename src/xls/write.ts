import { isExcelErrorValue, isRichText, splitCell } from '../core/cells';
import { parseRange } from '../core/cell-ref';
import { calculateColumnWidths } from '../core/column-width';
import { dateToExcelSerial, isDate, validateCellValue } from '../core/date-utils';
import { ExcelBridgeError, invalidInput } from '../core/errors';
import { checkPart } from '../core/parts';
import type { DefinedNamesPart } from '../core/parts';
import { rowIndexes } from '../core/rows';
import { prepareLayout } from '../core/sheet-layout';
import { validateSheetNames } from '../core/sheet-name';
import type { CellStyle, CellValue, RichTextCell } from '../core/types';
import type { ExcelData } from '../writer';
import { RecordWriter, isWideText } from './biff-writer';
import { compoundFile } from './cfb-write';
import { encodeFormula } from './formula-encode';
import type { EncodedFormula, EncodingBook } from './formula-encode';
import { DEFAULT_CELL_XF, XlsStyles } from './styles-write';

export interface XlsWriterOptions {
  definedNames?: DefinedNamesPart;
}

export const XLS_CONTENT_TYPE = 'application/vnd.ms-excel';

const BOF = 0x0809;
const EOF = 0x000a;
const INTERFACEHDR = 0x00e1;
const MMS = 0x00c1;
const INTERFACEEND = 0x00e2;
const WRITEACCESS = 0x005c;
const CODEPAGE = 0x0042;
const DSF = 0x0161;
const TABID = 0x013d;
const FNGROUPCOUNT = 0x009c;
const WINDOWPROTECT = 0x0019;
const PROTECT = 0x0012;
const PASSWORD = 0x0013;
const PROT4REV = 0x01af;
const PROT4REVPASS = 0x01bc;
const WINDOW1 = 0x003d;
const BACKUP = 0x0040;
const HIDEOBJ = 0x008d;
const DATEMODE = 0x0022;
const PRECISION = 0x000e;
const REFRESHALL = 0x01b7;
const BOOKBOOL = 0x00da;
const USESELFS = 0x0160;
const BOUNDSHEET = 0x0085;
const COUNTRY = 0x008c;
const SUPBOOK = 0x01ae;
const EXTERNSHEET = 0x0017;
const NAME = 0x0018;
const SST = 0x00fc;
const EXTSST = 0x00ff;
const CALCMODE = 0x000d;
const CALCCOUNT = 0x000c;
const REFMODE = 0x000f;
const ITERATION = 0x0011;
const DELTA = 0x0010;
const SAVERECALC = 0x005f;
const PRINTHEADERS = 0x002a;
const PRINTGRIDLINES = 0x002b;
const GRIDSET = 0x0082;
const GUTS = 0x0080;
const DEFAULTROWHEIGHT = 0x0225;
const WSBOOL = 0x0081;
const DEFCOLWIDTH = 0x0055;
const COLINFO = 0x007d;
const DIMENSIONS = 0x0200;
const ROW = 0x0208;
const NUMBER = 0x0203;
const RK = 0x027e;
const LABELSST = 0x00fd;
const BOOLERR = 0x0205;
const BLANK = 0x0201;
const FORMULA = 0x0006;
const STRING = 0x0207;
const WINDOW2 = 0x023e;
const PANE = 0x0041;
const SELECTION = 0x001d;
const MERGEDCELLS = 0x00e5;

const BIFF8 = 0x0600;
const GLOBALS_SUBSTREAM = 0x0005;
const WORKSHEET_SUBSTREAM = 0x0010;
const UNICODE_CODEPAGE = 1200;
const LAST_ROW = 0xffff;
const LAST_COLUMN = 0xff;
const ROWS_PER_BLOCK = 32;
const DEFAULT_ROW_HEIGHT = 300;
const DEFAULT_COLUMN_WIDTH = 2340;
const MAX_COLUMN_WIDTH = 255;
const MERGES_PER_RECORD = 1026;
const MAX_RECORD_DATA = 8224;
const STRINGS_PER_BUCKET = 8;
const MAX_EXTSST_BUCKETS = 1027;
const WRITE_ACCESS_SIZE = 112;
const SELF_REFERENCE = 0x0401;
const SHEET_STATES = { visible: 0, hidden: 1, veryHidden: 2 } as const;
const ERROR_CODES: Record<string, number> = {
  '#NULL!': 0x00,
  '#DIV/0!': 0x07,
  '#VALUE!': 0x0f,
  '#REF!': 0x17,
  '#NAME?': 0x1d,
  '#NUM!': 0x24,
  '#N/A': 0x2a,
};

interface SharedString {
  text: string;
  runs: Array<[start: number, font: number]>;
}

interface Workbook {
  styles: XlsStyles;
  strings: SharedString[];
  stringIndexes: Map<string, number>;
  stringCount: number;
  references: Map<string, number>;
  sheetIndexes: Map<string, number>;
  names: Array<{ name: string; sheet?: number; hidden?: boolean; formula: EncodedFormula }>;
}

const bookFor = (workbook: Workbook, sheet: number | undefined, names: string[]): EncodingBook => ({
  sheetIndex: name => workbook.sheetIndexes.get(name.toLowerCase()),
  nameIndex: name => {
    const key = name.toLowerCase();
    const local = names.findIndex(
      (entry, index) =>
        entry === key && sheet !== undefined && workbook.names[index]?.sheet === sheet
    );
    const index =
      local >= 0
        ? local
        : names.findIndex((entry, at) => entry === key && workbook.names[at]?.sheet === undefined);
    return index >= 0 ? index + 1 : undefined;
  },
  referenceIndex: (first, last) => {
    const key = `${first}:${last}`;
    let index = workbook.references.get(key);
    if (index === undefined) {
      index = workbook.references.size;
      workbook.references.set(key, index);
    }
    return index;
  },
});

const sharedString = (
  workbook: Workbook,
  text: string,
  runs: SharedString['runs'] = []
): number => {
  validateCellValue(text);
  workbook.stringCount += 1;
  const key = runs.length > 0 ? `${text}\u0000${JSON.stringify(runs)}` : text;
  let index = workbook.stringIndexes.get(key);
  if (index === undefined) {
    index = workbook.strings.length;
    workbook.strings.push({ text, runs });
    workbook.stringIndexes.set(key, index);
  }
  return index;
};

const richString = (workbook: Workbook, cell: RichTextCell, ref: string): number => {
  if (!Array.isArray(cell.richText)) throw invalidInput(`Cell ${ref} needs richText runs`);
  let text = '';
  const runs: SharedString['runs'] = [];
  for (const run of cell.richText) {
    if (typeof run?.text !== 'string')
      throw invalidInput(`Cell ${ref} has a rich text run without text`);
    if (run.text === '') continue;
    runs.push([text.length, workbook.styles.font(run)]);
    text += run.text;
  }
  return sharedString(workbook, text, runs);
};

const rkValue = (value: number, scratch: DataView): number | undefined => {
  const fitsInteger = (number: number) =>
    Number.isInteger(number) && number >= -(2 ** 29) && number < 2 ** 29;
  if (fitsInteger(value) && !Object.is(value, -0)) return ((value << 2) | 2) >>> 0;
  const hundred = Math.round(value * 100);
  if (fitsInteger(hundred) && hundred / 100 === value) return ((hundred << 2) | 3) >>> 0;
  scratch.setFloat64(0, value, true);
  const high = scratch.getUint32(4, true);
  return scratch.getUint32(0, true) === 0 && (high & 3) === 0 ? high : undefined;
};

const checkGrid = (row: number, column: number, what: string) => {
  if (row > LAST_ROW) {
    throw invalidInput(`${what} is in row ${row + 1}, outside the .xls grid of 65,536 rows`);
  }
  if (column > LAST_COLUMN) {
    throw invalidInput(`${what} is in column ${column + 1}, outside the .xls grid of 256 columns`);
  }
};

const cellReference = (row: number, column: number): string => {
  let letters = '';
  for (let remaining = column + 1; remaining > 0; remaining = Math.floor((remaining - 1) / 26)) {
    letters = String.fromCharCode(65 + ((remaining - 1) % 26)) + letters;
  }
  return `${letters}${row + 1}`;
};

const writeSheet = (
  workbook: Workbook,
  sheet: ExcelData,
  sheetIndex: number,
  isActive: boolean,
  nameKeys: string[]
): Uint8Array => {
  const out = new RecordWriter();
  const options = sheet.options ?? {};
  const data = sheet.data ?? [];
  const styles = sheet.styles ?? {};
  const book = bookFor(workbook, sheetIndex, nameKeys);
  const scratch = new DataView(new ArrayBuffer(8));
  const layout = prepareLayout(options);

  const populated = rowIndexes(data).filter(row => data[row]);
  const rows = [...new Set([...populated, ...layout.rows])].sort((a, b) => a - b);
  let firstRow = Infinity;
  let lastRow = -1;
  let firstColumn = Infinity;
  let lastColumn = -1;
  for (const row of populated) {
    const cells = data[row];
    const columns = rowIndexes(cells);
    if (columns.length === 0) continue;
    checkGrid(
      row,
      columns[columns.length - 1],
      `Cell ${cellReference(row, columns[columns.length - 1])}`
    );
    firstRow = Math.min(firstRow, row);
    lastRow = Math.max(lastRow, row);
    firstColumn = Math.min(firstColumn, columns[0]);
    lastColumn = Math.max(lastColumn, columns[columns.length - 1]);
  }
  for (const row of layout.rows) checkGrid(row, 0, `Row ${row + 1}`);

  out.record(BOF, writer =>
    writer.u16(BIFF8).u16(WORKSHEET_SUBSTREAM).u16(0x0dbb).u16(0x07cc).u32(0).u32(0x06)
  );
  out.record(CALCMODE, writer => writer.u16(1));
  out.record(CALCCOUNT, writer => writer.u16(100));
  out.record(REFMODE, writer => writer.u16(1));
  out.record(ITERATION, writer => writer.u16(0));
  out.record(DELTA, writer => writer.f64(0.001));
  out.record(SAVERECALC, writer => writer.u16(1));
  out.record(PRINTHEADERS, writer => writer.u16(0));
  out.record(PRINTGRIDLINES, writer => writer.u16(0));
  out.record(GRIDSET, writer => writer.u16(1));
  const maxRowLevel = Math.max(0, ...Object.values(options.rowOutlineLevels ?? {}).map(Number));
  const maxColumnLevel = Math.max(0, ...layout.columnOutlineLevels.values());
  out.record(GUTS, writer =>
    writer
      .u16(0)
      .u16(0)
      .u16(maxRowLevel ? maxRowLevel + 1 : 0)
      .u16(maxColumnLevel ? maxColumnLevel + 1 : 0)
  );
  out.record(DEFAULTROWHEIGHT, writer => writer.u16(0).u16(DEFAULT_ROW_HEIGHT));
  out.record(WSBOOL, writer => writer.u16(0x04c1));
  out.record(DEFCOLWIDTH, writer => writer.u16(8));

  const widths = options.columnWidths ?? (options.autoWidth ? calculateColumnWidths(data) : []);
  const columnCount = Math.max(
    widths.length,
    ...[...layout.hiddenColumns, ...layout.columnOutlineLevels.keys()].map(column => column + 1)
  );
  let pending: { first: number; last: number; width: number; flags: number } | undefined;
  const flushColumns = () => {
    if (!pending) return;
    const { first, last, width, flags } = pending;
    out.record(COLINFO, writer =>
      writer.u16(first).u16(last).u16(width).u16(DEFAULT_CELL_XF).u16(flags).u16(0)
    );
    pending = undefined;
  };
  for (let column = 0; column < columnCount; column++) {
    const width = widths[column];
    const hidden = layout.hiddenColumns.has(column);
    const level = layout.columnOutlineLevels.get(column) ?? 0;
    const hasWidth = width !== undefined && width !== null;
    if (
      hasWidth &&
      (typeof width !== 'number' ||
        !Number.isFinite(width) ||
        width < 0 ||
        width > MAX_COLUMN_WIDTH)
    ) {
      throw invalidInput(
        `Column ${column + 1} width ${String(width)} must be from 0 to ${MAX_COLUMN_WIDTH}`
      );
    }
    if (!hasWidth && !hidden && !level) {
      flushColumns();
      continue;
    }
    checkGrid(0, column, `Column ${column + 1}`);
    const units = hasWidth ? Math.round(width * 256) : DEFAULT_COLUMN_WIDTH;
    const flags = (hidden ? 0x0001 : 0) | (hasWidth ? 0x0002 : 0) | (level << 8);
    if (
      pending &&
      pending.last === column - 1 &&
      pending.width === units &&
      pending.flags === flags
    ) {
      pending.last = column;
    } else {
      flushColumns();
      pending = { first: column, last: column, width: units, flags };
    }
  }
  flushColumns();

  out.record(DIMENSIONS, writer =>
    lastRow < 0
      ? writer.u32(0).u32(0).u16(0).u16(0).u16(0)
      : writer
          .u32(firstRow)
          .u32(lastRow + 1)
          .u16(firstColumn)
          .u16(lastColumn + 1)
          .u16(0)
  );

  const writeCell = (row: number, column: number, cell: CellValue) => {
    const ref = cellReference(row, column);
    const style: CellStyle | undefined = styles[`${row}-${column}`];
    const { formula, value } = splitCell(cell);
    if (formula === '') throw invalidInput(`Cell ${ref} needs a formula`);
    if (value instanceof Date && !isDate(value)) {
      throw invalidInput(`Cell ${ref} holds an invalid Date`);
    }
    if (typeof value === 'number' && !Number.isFinite(value)) {
      throw invalidInput(`Cell ${ref} holds ${value}, which a worksheet cannot store`);
    }
    if (typeof value === 'object' && value !== null && !isDate(value)) {
      if ('error' in value) {
        if (!isExcelErrorValue(value.error)) {
          throw invalidInput(`Cell ${ref} holds ${value.error}, which a worksheet cannot store`);
        }
      } else if (!isRichText(value) || formula !== undefined) {
        throw invalidInput(`Cell ${ref} needs a string formula or text`);
      }
    }
    if (typeof value === 'string') validateCellValue(value);
    const xf = workbook.styles.xf(style, isDate(value));
    const header = (writer: RecordWriter) => writer.u16(row).u16(column).u16(xf);

    const encoded = formula === undefined ? undefined : encodeFormula(formula, book);
    if (encoded && encoded.tokens.length + encoded.extra.length + 22 <= MAX_RECORD_DATA) {
      const result = value as Exclude<typeof value, RichTextCell>;
      out.begin(FORMULA);
      header(out);
      if (result === null || result === undefined || result === '') {
        out.u8(3).zeros(5).u16(0xffff);
      } else if (typeof result === 'string') {
        out.u8(0).zeros(5).u16(0xffff);
      } else if (typeof result === 'boolean') {
        out
          .u8(1)
          .u8(0)
          .u8(result ? 1 : 0)
          .zeros(3)
          .u16(0xffff);
      } else if (typeof result === 'number') {
        out.f64(result);
      } else if (result instanceof Date) {
        out.f64(dateToExcelSerial(result));
      } else {
        out.u8(2).u8(0).u8(ERROR_CODES[result.error]).zeros(3).u16(0xffff);
      }
      out
        .u16(result === null || result === undefined ? 0x0001 : 0)
        .u32(0)
        .u16(encoded.tokens.length)
        .bytes(encoded.tokens)
        .bytes(encoded.extra)
        .end();
      if (typeof result === 'string' && result !== '') {
        const wide = isWideText(result);
        out
          .begin(STRING)
          .u16(result.length)
          .u8(wide ? 1 : 0)
          .continuedCharacters(result)
          .end();
      }
      return;
    }

    if (value === null || value === undefined) {
      if (style) out.record(BLANK, header);
      return;
    }
    if (typeof value === 'string') {
      const index = sharedString(workbook, value);
      out.record(LABELSST, writer => header(writer).u32(index));
    } else if (typeof value === 'boolean') {
      out.record(BOOLERR, writer =>
        header(writer)
          .u8(value ? 1 : 0)
          .u8(0)
      );
    } else if (typeof value === 'number' || value instanceof Date) {
      const number = typeof value === 'number' ? value : dateToExcelSerial(value);
      const rk = rkValue(number, scratch);
      if (rk === undefined) out.record(NUMBER, writer => header(writer).f64(number));
      else out.record(RK, writer => header(writer).u32(rk));
    } else if ('error' in value) {
      const code = ERROR_CODES[value.error as string];
      out.record(BOOLERR, writer => header(writer).u8(code).u8(1));
    } else {
      const index = richString(workbook, value, ref);
      out.record(LABELSST, writer => header(writer).u32(index));
    }
  };

  const rowHeights = options.rowHeights ?? {};
  const rowLevels = options.rowOutlineLevels ?? {};
  const hiddenRows = new Set(options.hiddenRows ?? []);
  for (let start = 0; start < rows.length;) {
    const block = Math.floor(rows[start] / ROWS_PER_BLOCK);
    let stop = start;
    while (stop < rows.length && Math.floor(rows[stop] / ROWS_PER_BLOCK) === block) stop++;
    const blockRows = rows.slice(start, stop);
    for (const row of blockRows) {
      const columns = data[row] ? rowIndexes(data[row]) : [];
      const height = rowHeights[row];
      const level = Number(rowLevels[row] ?? 0);
      out.record(ROW, writer =>
        writer
          .u16(row)
          .u16(columns.length ? columns[0] : 0)
          .u16(columns.length ? columns[columns.length - 1] + 1 : 0)
          .u16(height ? Math.round(height * 20) : DEFAULT_ROW_HEIGHT)
          .u16(0)
          .u16(0)
          .u16(0x0100 | level | (hiddenRows.has(row) ? 0x20 : 0) | (height ? 0x40 : 0))
          .u16(DEFAULT_CELL_XF)
      );
    }
    for (const row of blockRows) {
      data[row]?.forEach((cell, column) => writeCell(row, column, cell));
    }
    start = stop;
  }

  const frozen = options.freezePane;
  const frozenRows = frozen?.row ?? 0;
  const frozenColumns = frozen?.col ?? 0;
  const isFrozen = frozenRows > 0 || frozenColumns > 0;
  if (isFrozen) checkGrid(frozenRows, frozenColumns, 'The freeze pane');
  out.record(WINDOW2, writer =>
    writer
      .u16(0x00b6 | (isActive ? 0x0600 : 0) | (isFrozen ? 0x0108 : 0))
      .u16(0)
      .u16(0)
      .u16(64)
      .zeros(10)
  );
  const activePane = !isFrozen ? 3 : frozenRows && frozenColumns ? 0 : frozenRows ? 2 : 1;
  if (isFrozen) {
    out.record(PANE, writer =>
      writer
        .u16(frozenColumns)
        .u16(frozenRows)
        .u16(frozenRows)
        .u16(frozenColumns)
        .u8(activePane)
        .u8(0)
    );
  }
  out.record(SELECTION, writer =>
    writer
      .u8(activePane)
      .u16(frozenRows)
      .u16(frozenColumns)
      .u16(0)
      .u16(1)
      .u16(frozenRows)
      .u16(frozenRows)
      .u8(frozenColumns)
      .u8(frozenColumns)
  );

  const merges = (sheet.mergeCells ?? []).map(range => {
    const parsed = parseRange(range);
    checkGrid(parsed.end.row, parsed.end.col, `Merged range ${range}`);
    return parsed;
  });
  merges.forEach((range, index) => {
    for (let other = 0; other < index; other++) {
      const previous = merges[other];
      if (
        range.start.row <= previous.end.row &&
        previous.start.row <= range.end.row &&
        range.start.col <= previous.end.col &&
        previous.start.col <= range.end.col
      ) {
        throw invalidInput(
          `Merged ranges ${sheet.mergeCells?.[other]} and ${sheet.mergeCells?.[index]} overlap`
        );
      }
    }
  });
  for (let first = 0; first < merges.length; first += MERGES_PER_RECORD) {
    const chunk = merges.slice(first, first + MERGES_PER_RECORD);
    out.record(MERGEDCELLS, writer => {
      writer.u16(chunk.length);
      for (const { start, end } of chunk)
        writer.u16(start.row).u16(end.row).u16(start.col).u16(end.col);
    });
  }

  out.record(EOF);
  return out.output();
};

const writeSharedStrings = (out: RecordWriter, workbook: Workbook) => {
  const buckets: Array<[streamOffset: number, recordOffset: number]> = [];
  const bucketSize = Math.max(
    STRINGS_PER_BUCKET,
    Math.ceil(workbook.strings.length / MAX_EXTSST_BUCKETS)
  );
  out.begin(SST).u32(workbook.stringCount).u32(workbook.strings.length);
  workbook.strings.forEach(({ text, runs }, index) => {
    const wide = isWideText(text);
    const header = 3 + (runs.length ? 2 : 0) + (text.length ? (wide ? 2 : 1) : 0);
    if (out.room < header) out.continueRecord();
    if (index % bucketSize === 0) buckets.push([out.length, out.offsetInRecord]);
    out.u16(text.length).u8((wide ? 0x01 : 0) | (runs.length ? 0x08 : 0));
    if (runs.length) out.u16(runs.length);
    out.continuedCharacters(text);
    for (const [start, font] of runs) {
      if (out.room < 4) out.continueRecord();
      out.u16(start).u16(font);
    }
  });
  out.end();
  out.record(EXTSST, writer => {
    writer.u16(bucketSize);
    for (const [streamOffset, recordOffset] of buckets) {
      writer.u32(streamOffset).u16(recordOffset).u16(0);
    }
  });
};

const encodeNames = (
  workbook: Workbook,
  options: XlsWriterOptions,
  sheetNames: string[]
): string[] => {
  const resolved =
    checkPart<DefinedNamesPart>(options.definedNames, 'definedNames')?.resolve(sheetNames) ?? [];
  let candidates = resolved;
  for (;;) {
    const keys = candidates.map(entry => entry.name.toLowerCase());
    workbook.names = candidates.map(entry => ({
      name: entry.name,
      sheet: entry.localSheetId,
      hidden: entry.hidden,
      formula: { tokens: new Uint8Array(0), extra: new Uint8Array(0) },
    }));
    const encoded = candidates.map(entry =>
      encodeFormula(entry.value, bookFor(workbook, entry.localSheetId, keys), true)
    );
    if (encoded.every(Boolean)) {
      encoded.forEach((formula, index) => {
        workbook.names[index].formula = formula as EncodedFormula;
      });
      return keys;
    }
    candidates = candidates.filter((_, index) => encoded[index]);
  }
};

const writeGlobals = (
  workbook: Workbook,
  sheets: ExcelData[],
  sheetNames: string[],
  states: number[],
  activeSheet: number,
  sheetBytes: Uint8Array[]
): Uint8Array => {
  const out = new RecordWriter();
  out.record(BOF, writer =>
    writer.u16(BIFF8).u16(GLOBALS_SUBSTREAM).u16(0x0dbb).u16(0x07cc).u32(0).u32(0x06)
  );
  out.record(INTERFACEHDR, writer => writer.u16(UNICODE_CODEPAGE));
  out.record(MMS, writer => writer.u16(0));
  out.record(INTERFACEEND);
  out.record(WRITEACCESS, writer => {
    const start = writer.length;
    writer.longString('excel-bridge');
    while (writer.length - start < WRITE_ACCESS_SIZE) writer.u8(0x20);
  });
  out.record(CODEPAGE, writer => writer.u16(UNICODE_CODEPAGE));
  out.record(DSF, writer => writer.u16(0));
  out.record(TABID, writer => sheets.forEach((_, index) => writer.u16(index + 1)));
  out.record(FNGROUPCOUNT, writer => writer.u16(0x0e));
  out.record(WINDOWPROTECT, writer => writer.u16(0));
  out.record(PROTECT, writer => writer.u16(0));
  out.record(PASSWORD, writer => writer.u16(0));
  out.record(PROT4REV, writer => writer.u16(0));
  out.record(PROT4REVPASS, writer => writer.u16(0));
  out.record(WINDOW1, writer =>
    writer
      .u16(0x0168)
      .u16(0x001e)
      .u16(0x3a5c)
      .u16(0x2328)
      .u16(0x0038)
      .u16(activeSheet)
      .u16(0)
      .u16(1)
      .u16(0x0258)
  );
  out.record(BACKUP, writer => writer.u16(0));
  out.record(HIDEOBJ, writer => writer.u16(0));
  out.record(DATEMODE, writer => writer.u16(0));
  out.record(PRECISION, writer => writer.u16(1));
  out.record(REFRESHALL, writer => writer.u16(0));
  out.record(BOOKBOOL, writer => writer.u16(0));
  workbook.styles.write(out);
  out.record(USESELFS, writer => writer.u16(0));

  const sheetOffsets: number[] = [];
  sheetNames.forEach((name, index) => {
    out.record(BOUNDSHEET, writer => {
      sheetOffsets.push(writer.length);
      writer.u32(0).u8(states[index]).u8(0).shortString(name);
    });
  });
  out.record(COUNTRY, writer => writer.u16(1).u16(1));
  if (workbook.references.size > 0) {
    out.record(SUPBOOK, writer => writer.u16(sheets.length).u16(SELF_REFERENCE));
    out.record(EXTERNSHEET, writer => {
      writer.u16(workbook.references.size);
      for (const key of workbook.references.keys()) {
        const [first, last] = key.split(':').map(Number);
        writer.u16(0).u16(first).u16(last);
      }
    });
  }
  for (const { name, sheet, hidden, formula } of workbook.names) {
    const wide = isWideText(name);
    out.record(NAME, writer =>
      writer
        .u16(hidden ? 0x0001 : 0)
        .u8(0)
        .u8(name.length)
        .u16(formula.tokens.length)
        .u16(0)
        .u16(sheet === undefined ? 0 : sheet + 1)
        .zeros(4)
        .u8(wide ? 1 : 0)
        .characters(name, wide)
        .bytes(formula.tokens)
        .bytes(formula.extra)
    );
  }
  writeSharedStrings(out, workbook);
  out.record(EOF);

  const globals = out.output();
  let offset = globals.length;
  sheetOffsets.forEach((at, index) => {
    out.patchU32(at, offset);
    offset += sheetBytes[index].length;
  });
  const stream = new Uint8Array(offset);
  stream.set(out.output());
  let position = globals.length;
  for (const bytes of sheetBytes) {
    stream.set(bytes, position);
    position += bytes.length;
  }
  return stream;
};

export const createXlsBuffer = (
  sheets: ExcelData[],
  options: XlsWriterOptions = {}
): Uint8Array => {
  if (!Array.isArray(sheets)) throw invalidInput('createXlsBuffer expects an array of sheets');
  const sheetNames = sheets.map((sheet, index) => sheet.options?.name || `Sheet${index + 1}`);
  validateSheetNames(sheetNames);
  const states = sheets.map(sheet => SHEET_STATES[sheet.options?.state ?? 'visible'] ?? 0);
  const activeSheet = states.indexOf(0);
  if (activeSheet < 0) throw invalidInput('At least one sheet must be visible');

  const workbook: Workbook = {
    styles: new XlsStyles(),
    strings: [],
    stringIndexes: new Map(),
    stringCount: 0,
    references: new Map(),
    sheetIndexes: new Map(sheetNames.map((name, index) => [name.toLowerCase(), index])),
    names: [],
  };
  const nameKeys = encodeNames(workbook, options, sheetNames);
  const sheetBytes = sheets.map((sheet, index) =>
    writeSheet(workbook, sheet, index, index === activeSheet, nameKeys)
  );
  return compoundFile(
    'Workbook',
    writeGlobals(workbook, sheets, sheetNames, states, activeSheet, sheetBytes)
  );
};

export const createXls = (sheets: ExcelData[], options?: XlsWriterOptions): Blob => {
  if (typeof Blob === 'undefined') {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'Blob is not available in this environment. Use createXlsBuffer() for Node.js.'
    );
  }
  return new Blob([createXlsBuffer(sheets, options) as BlobPart], { type: XLS_CONTENT_TYPE });
};
