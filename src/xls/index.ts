import { readUint16, readUint32 } from '../core/bytes';
import { BUILT_IN_NUMBER_FORMATS } from '../core/number-formats';
import { ExcelBridgeError, invalidInput, limitExceeded } from '../core/errors';
import { indexToCoordinate } from '../core/cell-ref';
import { excelSerialToDate, isDate, isDateNumFmtId } from '../core/date-utils';
import { toBytes } from '../core/package-paths';
import { resolveLimits } from '../core/reader-limits';
import type { ExcelReaderOptions, ReaderLimitOptions } from '../core/reader-limits';
import { isRowHeight } from '../core/row-height';
import type { ParsedBorder } from '../core/borders';
import type { CellStyle } from '../core/types';
import type { ParsedCell, ParsedRow, ParsedSheet, ParsedWorkbook } from '../reader';
import { excel95Unsupported, invalidFile, readWorkbookStream, unsupported } from './cfb';
import { cursorOver, nextString, readInteger, readSharedStrings, readString } from './strings';
import { ERROR_CODES } from './error-codes';
import { decodeFormula } from './formula';
import type { FormulaBook, ReferencedBook } from './formula';

const BOF = 0x0809;
const EOF = 0x000a;
const CONTINUE = 0x003c;
const FILEPASS = 0x002f;
const DATEMODE = 0x0022;
const BOUNDSHEET = 0x0085;
const SST = 0x00fc;
const FORMAT = 0x041e;
const XF = 0x00e0;
const NUMBER = 0x0203;
const RK = 0x027e;
const MULRK = 0x00bd;
const LABELSST = 0x00fd;
const LABEL = 0x0204;
const RSTRING = 0x00d6;
const BOOLERR = 0x0205;
const FORMULA = 0x0006;
const STRING = 0x0207;
const ROW = 0x0208;
const COLINFO = 0x007d;
const MERGEDCELLS = 0x00e5;
const WINDOW2 = 0x023e;
const PANE = 0x0041;
const NAME = 0x0018;
const SUPBOOK = 0x01ae;
const EXTERNNAME = 0x0023;
const EXTERNSHEET = 0x0017;
const SHRFMLA = 0x04bc;
const ARRAY = 0x0221;
const PTG_EXP = 0x01;
const SELF_REFERENCE = 0x0401;
const ADD_IN_REFERENCE = 0x3a01;
const BUILT_IN_NAMES = [
  'Consolidate_Area',
  'Auto_Open',
  'Auto_Close',
  'Extract',
  'Database',
  'Criteria',
  'Print_Area',
  'Print_Titles',
  'Recorder',
  'Data_Form',
  'Auto_Activate',
  'Auto_Deactivate',
  'Sheet_Title',
  '_FilterDatabase',
];

let minimumRecordSizes: Record<number, number> | undefined;

const minimumSizeOf = (type: number): number =>
  (minimumRecordSizes ??= {
    [BOF]: 4,
    [DATEMODE]: 2,
    [BOUNDSHEET]: 8,
    [SST]: 8,
    [FORMAT]: 5,
    [XF]: 4,
    [NUMBER]: 14,
    [RK]: 10,
    [MULRK]: 6,
    [LABELSST]: 10,
    [LABEL]: 9,
    [RSTRING]: 9,
    [BOOLERR]: 8,
    [FORMULA]: 14,
    [STRING]: 3,
    [ROW]: 16,
    [COLINFO]: 10,
    [MERGEDCELLS]: 2,
    [WINDOW2]: 2,
    [PANE]: 4,
  })[type] ?? 0;

const BIFF5_VERSION = 0x0500;
const BIFF8_VERSION = 0x0600;
const GLOBALS_SUBSTREAM = 0x0005;
const WORKSHEET_SUBSTREAM = 0x0010;
const LAST_COLUMN = 255;
const MAX_COLUMN_WIDTH = 255;

type CellContent =
  | { type: 'string'; value: string }
  | { type: 'number'; value: number }
  | { type: 'boolean'; value: boolean }
  | { type: 'date'; value: Date }
  | { type: 'error'; value: string };

interface BiffRecord {
  type: number;
  start: number;
  end: number;
}

interface SheetEntry {
  name: string;
  offset: number;
  state?: 'hidden' | 'veryHidden';
}

interface Globals {
  sheets: SheetEntry[];
  strings: string[];
  formats: Record<number, string>;
  xfFormats: number[];
  date1904: boolean;
  book: FormulaBook;
}

interface FormulaDefinition {
  start: number;
  size: number;
  end: number;
  isArray: boolean;
}

interface WorkbookContext {
  stream: Uint8Array;
  view: DataView;
  globals: Globals;
  numberFormats: (string | undefined)[];
  dateStyles: boolean[];
  limits: Required<ReaderLimitOptions>;
  cells: number;
  scannedBytes: number;
}

const recordAt = (stream: Uint8Array, offset: number): BiffRecord => {
  const start = offset + 4;
  const end = start + readUint16(stream, offset + 2);
  if (end > stream.length) throw invalidFile('A record runs past the end of the Workbook stream');
  const type = readUint16(stream, offset);
  if (end - start < minimumSizeOf(type)) {
    throw invalidFile(`A record of type 0x${type.toString(16)} is too short`);
  }
  return { type, start, end };
};

const continuedRanges = (stream: Uint8Array, record: BiffRecord) => {
  const ranges = [record.start, record.end];
  let next = record.end;
  while (next + 4 <= stream.length && readUint16(stream, next) === CONTINUE) {
    const part = recordAt(stream, next);
    ranges.push(part.start, part.end);
    next = part.end;
  }
  return { ranges, next };
};

const checkBof = (stream: Uint8Array, record: BiffRecord): number => {
  if (record.type !== BOF) throw invalidFile('A substream does not start with a BOF record');
  const version = readUint16(stream, record.start);
  if (version === BIFF5_VERSION) throw excel95Unsupported();
  if (version !== BIFF8_VERSION)
    throw invalidFile(`Unknown BIFF version 0x${version.toString(16)}`);
  return readUint16(stream, record.start + 2);
};

const readGlobals = (stream: Uint8Array, limits: Required<ReaderLimitOptions>): Globals => {
  const first = recordAt(stream, 0);
  if (checkBof(stream, first) !== GLOBALS_SUBSTREAM) {
    throw invalidFile('The Workbook stream does not start with the workbook globals');
  }
  const book: FormulaBook = { sheetNames: [], definedNames: [], books: [], references: [] };
  const globals: Globals = {
    sheets: [],
    strings: [],
    formats: {},
    xfFormats: [],
    date1904: false,
    book,
  };
  let sheetCount = 0;
  let externalBooks = 0;
  const attempt = <T>(read: () => T): T | undefined => {
    try {
      return read();
    } catch {
      return undefined;
    }
  };
  for (let offset = first.end; offset < stream.length;) {
    const record = recordAt(stream, offset);
    const { type, start, end } = record;
    offset = end;
    if (type === EOF) return globals;
    if (type === FILEPASS) {
      throw unsupported(
        'The workbook is encrypted with a password. Remove the password and save it again'
      );
    }
    if (type === DATEMODE) globals.date1904 = readUint16(stream, start) === 1;
    if (type === XF) globals.xfFormats.push(readUint16(stream, start + 2));
    if (type === FORMAT) {
      globals.formats[readUint16(stream, start)] = readString(stream, [start + 2, end], 2);
    }
    if (type === SST) {
      const continued = continuedRanges(stream, record);
      globals.strings = readSharedStrings(stream, continued.ranges);
      offset = continued.next;
    }
    if (type === NAME) {
      book.definedNames.push(
        attempt(() => {
          const cursor = cursorOver(stream, [start + 14, end]);
          const name = nextString(cursor, stream[start + 3]);
          return readUint16(stream, start) & 0x20
            ? `_xlnm.${BUILT_IN_NAMES[name.charCodeAt(0)] ?? name}`
            : name;
        })
      );
    }
    if (type === SUPBOOK) {
      const continued = continuedRanges(stream, record);
      offset = continued.next;
      const marker = readUint16(stream, start + 2);
      const referenced: ReferencedBook = {
        kind:
          marker === SELF_REFERENCE ? 'self' : marker === ADD_IN_REFERENCE ? 'addIn' : 'external',
        number: 0,
        sheetNames: [],
        names: [],
      };
      if (referenced.kind === 'external') {
        externalBooks += 1;
        referenced.number = externalBooks;
        attempt(() => {
          const cursor = cursorOver(stream, continued.ranges);
          const sheets = readInteger(cursor, 2);
          nextString(cursor, readInteger(cursor, 2));
          for (let index = 0; index < sheets; index++) {
            referenced.sheetNames.push(nextString(cursor, readInteger(cursor, 2)));
          }
        });
      }
      book.books.push(referenced);
    }
    if (type === EXTERNNAME && end - start >= 8) {
      const name = attempt(() => readString(stream, [start + 6, end], 1));
      book.books.at(-1)?.names.push(name ?? '');
    }
    if (type === EXTERNSHEET) {
      const continued = continuedRanges(stream, record);
      offset = continued.next;
      attempt(() => {
        const cursor = cursorOver(stream, continued.ranges);
        const count = readInteger(cursor, 2);
        for (let index = 0; index < count; index++) {
          book.references.push([
            readInteger(cursor, 2),
            readInteger(cursor, 2),
            readInteger(cursor, 2),
          ]);
        }
      });
    }
    if (type === BOUNDSHEET) {
      sheetCount += 1;
      if (sheetCount > limits.maxSheets) {
        throw limitExceeded(
          'maxSheets',
          limits.maxSheets,
          `Workbook has at least ${sheetCount} sheets`
        );
      }
      const isWorksheet = stream[start + 5] === 0;
      const readName = () => readString(stream, [start + 6, end], 1);
      const name = isWorksheet ? readName() : attempt(readName);
      book.sheetNames.push(name ?? '');
      if (!isWorksheet) continue;
      const visibility = stream[start + 4] & 3;
      globals.sheets.push({
        name: name as string,
        offset: readUint32(stream, start),
        ...(visibility === 1
          ? { state: 'hidden' }
          : visibility === 2
            ? { state: 'veryHidden' }
            : {}),
      });
    }
  }
  throw invalidFile('The workbook globals end without an EOF record');
};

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

const readSheet = (context: WorkbookContext, entry: SheetEntry): ParsedSheet | undefined => {
  const { stream, view, globals, limits } = context;
  const bof = recordAt(stream, entry.offset);
  if (checkBof(stream, bof) !== WORKSHEET_SUBSTREAM) return undefined;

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
  let frozen = false;
  let frozenRows = 0;
  let frozenColumns = 0;
  let pendingString: { value: string } | undefined;
  let lastFormula = '';
  const formulaDefinitions = new Map<string, FormulaDefinition>();
  const sharedFormulaCells: Array<{ cell: ParsedCell; row: number; column: number; key: string }> =
    [];

  const attachFormula = (cell: ParsedCell, start: number, end: number) => {
    if (end - start < 22) return;
    const size = readUint16(stream, start + 20);
    const tokens = start + 22;
    const { rowIndex: row, columnIndex: column } = cell;
    if (size === 5 && stream[tokens] === PTG_EXP && tokens + 5 <= end) {
      const key = `${readUint16(stream, tokens + 1)}-${readUint16(stream, tokens + 3)}`;
      sharedFormulaCells.push({ cell, row, column, key });
      return;
    }
    const formula = decodeFormula(stream, tokens, size, end, row, column, globals.book);
    if (formula !== undefined) cell.formula = formula;
  };

  const defineFormula = (end: number, tokens: number, isArray: boolean) => {
    if (!lastFormula || tokens > end) return;
    formulaDefinitions.set(lastFormula, {
      start: tokens,
      size: readUint16(stream, tokens - 2),
      end,
      isArray,
    });
  };

  const place = (row: number, column: number, xf: number, content: CellContent) => {
    if (column > LAST_COLUMN) {
      throw invalidFile(`A cell in column ${column + 1} is outside the .xls grid of 256 columns`);
    }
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
    const cell: ParsedCell = {
      coordinate: indexToCoordinate(row, column),
      rowIndex: row,
      columnIndex: column,
      ...content,
    };
    cells[column] = cell;
    const numberFormat = context.numberFormats[xf];
    if (numberFormat) styles[`${row}-${column}`] = { numberFormat };
    return cell;
  };

  const numberContent = (value: number, xf: number): CellContent => {
    if (!Number.isFinite(value)) return { type: 'error', value: '#NUM!' };
    if (context.dateStyles[xf]) {
      const date = excelSerialToDate(value, globals.date1904);
      if (isDate(date)) return { type: 'date', value: date };
    }
    return { type: 'number', value };
  };

  const errorContent = (code: number): CellContent => ({
    type: 'error',
    value: ERROR_CODES[code] ?? '#N/A',
  });

  let offset = bof.end;
  let depth = 0;
  while (offset < stream.length) {
    const record = recordAt(stream, offset);
    const { type, start, end } = record;
    offset = end;
    if (type === BOF) depth += 1;
    else if (type === EOF) {
      if (depth === 0) break;
      depth -= 1;
    }
    if (depth > 0) continue;

    const row = readUint16(stream, start);
    const column = readUint16(stream, start + 2);
    const xf = readUint16(stream, start + 4);
    switch (type) {
      case NUMBER:
        place(row, column, xf, numberContent(view.getFloat64(start + 6, true), xf));
        break;
      case RK:
        place(row, column, xf, numberContent(rkValue(readUint32(stream, start + 6), scratch), xf));
        break;
      case MULRK:
        for (let at = start + 4; at + 8 <= end; at += 6) {
          const cellXf = readUint16(stream, at);
          const value = rkValue(readUint32(stream, at + 2), scratch);
          place(row, column + (at - start - 4) / 6, cellXf, numberContent(value, cellXf));
        }
        break;
      case LABELSST:
        place(row, column, xf, {
          type: 'string',
          value: globals.strings[readUint32(stream, start + 6)] ?? '',
        });
        break;
      case LABEL:
      case RSTRING:
        place(row, column, xf, { type: 'string', value: readString(stream, [start + 6, end], 2) });
        break;
      case BOOLERR:
        place(
          row,
          column,
          xf,
          stream[start + 7]
            ? errorContent(stream[start + 6])
            : { type: 'boolean', value: stream[start + 6] !== 0 }
        );
        break;
      case FORMULA: {
        lastFormula = `${row}-${column}`;
        const result = start + 6;
        let content: CellContent | undefined;
        const kind = stream[result];
        if (readUint16(stream, result + 6) !== 0xffff) {
          content = numberContent(view.getFloat64(result, true), xf);
        } else if (kind === 0 || kind === 3) {
          content = { type: 'string', value: '' };
        } else if (kind === 1) {
          content = { type: 'boolean', value: stream[result + 2] !== 0 };
        } else if (kind === 2) {
          content = errorContent(stream[result + 2]);
        }
        if (!content) break;
        const cell = place(row, column, xf, content);
        if (content.type === 'string' && kind === 0) pendingString = cell as { value: string };
        attachFormula(cell, start, end);
        break;
      }
      case SHRFMLA:
        defineFormula(end, start + 10, false);
        break;
      case ARRAY:
        defineFormula(end, start + 14, true);
        break;
      case STRING: {
        const continued = continuedRanges(stream, record);
        offset = continued.next;
        if (pendingString) pendingString.value = readString(stream, continued.ranges, 2);
        pendingString = undefined;
        break;
      }
      case ROW: {
        const height = (readUint16(stream, start + 6) & 0x7fff) / 20;
        const flags = readUint16(stream, start + 12);
        if (flags & 0x07) rowOutlineLevels[row] = flags & 0x07;
        if (flags & 0x20) hiddenRows.add(row);
        if (flags & 0x40 && isRowHeight(height)) rowHeights[row] = height;
        break;
      }
      case COLINFO: {
        hasColumnInfo = true;
        const firstColumn = readUint16(stream, start);
        const lastColumn = Math.min(readUint16(stream, start + 2), LAST_COLUMN);
        const width = readUint16(stream, start + 4) / 256;
        const flags = readUint16(stream, start + 8);
        const outlineLevel = (flags >> 8) & 0x07;
        const keepsWidth = width <= MAX_COLUMN_WIDTH && (outlineLevel === 0 || (flags & 2) !== 0);
        for (let index = firstColumn; index <= lastColumn; index++) {
          if (keepsWidth) columnWidths[index] = width;
          if (flags & 1) hiddenColumns.add(index);
          if (outlineLevel > 0) columnOutlineLevels[index] = outlineLevel;
        }
        break;
      }
      case MERGEDCELLS:
        for (let at = start + 2; at + 8 <= end; at += 8) {
          const [firstRow, lastRow, firstColumn, lastColumn] = [0, 2, 4, 6].map(shift =>
            readUint16(stream, at + shift)
          );
          if (firstRow <= lastRow && firstColumn <= lastColumn && lastColumn <= LAST_COLUMN) {
            mergeCells.push(
              `${indexToCoordinate(firstRow, firstColumn)}:${indexToCoordinate(lastRow, lastColumn)}`
            );
          }
        }
        break;
      case WINDOW2:
        frozen = (readUint16(stream, start) & 0x0008) !== 0;
        break;
      case PANE:
        frozenColumns = readUint16(stream, start);
        frozenRows = readUint16(stream, start + 2);
        break;
    }
  }

  for (const { cell, row, column, key } of sharedFormulaCells) {
    const definition = formulaDefinitions.get(key);
    if (!definition || (definition.isArray && key !== `${row}-${column}`)) continue;
    const { start, size, end } = definition;
    const formula = decodeFormula(stream, start, size, end, row, column, globals.book);
    if (formula !== undefined) cell.formula = formula;
  }

  context.scannedBytes += offset - entry.offset;
  if (context.scannedBytes > stream.length) {
    throw invalidFile('Two sheets of the workbook point at the same records');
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
  const freezePane =
    frozen && (frozenRows || frozenColumns)
      ? {
          ...(frozenRows ? { row: frozenRows } : {}),
          ...(frozenColumns ? { col: frozenColumns } : {}),
        }
      : undefined;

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

export const parseXls = (
  input: Uint8Array | ArrayBuffer,
  options?: ExcelReaderOptions
): ParsedWorkbook => {
  const bytes = toBytes(input, '.xls');
  const limits = resolveLimits(options);
  try {
    const stream = readWorkbookStream(bytes, limits);
    const globals = readGlobals(stream, limits);
    const context: WorkbookContext = {
      stream,
      view: new DataView(stream.buffer, stream.byteOffset, stream.byteLength),
      globals,
      numberFormats: globals.xfFormats.map(
        format => globals.formats[format] ?? BUILT_IN_NUMBER_FORMATS[format]
      ),
      dateStyles: globals.xfFormats.map(format => isDateNumFmtId(format, globals.formats)),
      limits,
      cells: 0,
      scannedBytes: 0,
    };
    const sheets: ParsedSheet[] = [];
    for (const entry of globals.sheets) {
      const sheet = readSheet(context, entry);
      if (sheet) sheets.push(sheet);
    }
    return { sheets, ...(globals.date1904 ? { date1904: true } : {}), metadata: {} };
  } catch (error) {
    throw new ExcelBridgeError(
      failureCode(error),
      `Failed to parse .xls file: ${error instanceof Error ? error.message : 'Unknown error'}`,
      { cause: error, limit: error instanceof ExcelBridgeError ? error.limit : undefined }
    );
  }
};

export const parseXlsFromFile = async (
  file: Blob,
  options?: ExcelReaderOptions
): Promise<ParsedWorkbook> => {
  if (typeof (file as Partial<Blob> | null)?.arrayBuffer !== 'function') {
    throw invalidInput('Expected a Blob or a File with the .xls bytes');
  }
  return parseXls(await file.arrayBuffer(), options);
};
