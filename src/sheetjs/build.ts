import { invalidInput } from '../core/errors';
import { decode_cell, encode_cell, encode_col, encode_range, safe_decode_range } from './address';
import { DEFAULT_DATE_FORMAT, datenum, isDateFormat, localToUtc, ssfFormat } from './cells';
import type {
  CellAddress,
  CellObject,
  JSON2SheetOpts,
  OriginOption,
  Range,
  SheetAOAOpts,
  WorkSheet,
} from './types';

const FAR_AWAY = 10_000_000;
const VALUE_ERROR = 0x0f;
const DIV0_ERROR = 0x07;

const originOf = (origin: OriginOption['origin']): CellAddress => {
  if (origin === undefined || origin === null) return { r: 0, c: 0 };
  if (typeof origin === 'number') return { r: origin, c: 0 };
  return typeof origin === 'string' ? decode_cell(origin) : origin;
};

const isCellObject = (value: unknown): value is CellObject =>
  typeof value === 'object' && value !== null && !Array.isArray(value) && !(value instanceof Date);

const aoaCell = (value: unknown, options: SheetAOAOpts): CellObject | undefined => {
  if (isCellObject(value)) return value;
  const cell: CellObject = { t: 's' };
  let content = value;
  if (Array.isArray(value)) {
    cell.f = value[1] as string;
    content = value[0];
  }
  if (content === null) {
    if (cell.f) return { ...cell, t: 'n', v: null } as unknown as CellObject;
    if (options.nullError) return { t: 'e', v: 0 };
    return options.sheetStubs ? ({ t: 'z', v: null } as unknown as CellObject) : undefined;
  }
  if (typeof content === 'number') {
    if (Number.isFinite(content)) return { ...cell, t: 'n', v: content };
    return { ...cell, t: 'e', v: Number.isNaN(content) ? VALUE_ERROR : DIV0_ERROR };
  }
  if (typeof content === 'boolean') return { ...cell, t: 'b', v: content };
  if (content instanceof Date) {
    const z = options.dateNF ?? DEFAULT_DATE_FORMAT;
    const date = options.UTC ? content : localToUtc(content);
    const serial = datenum(date, options.date1904);
    const w = ssfFormat(z, serial);
    return options.cellDates
      ? { ...cell, t: 'd', v: date, z, w }
      : { ...cell, t: 'n', v: serial, z, w };
  }
  return { ...cell, t: 's', v: content as string };
};

export function sheet_add_aoa(
  worksheet: WorkSheet | null | undefined,
  data: unknown[][],
  options: SheetAOAOpts = {}
): WorkSheet {
  const sheet: WorkSheet = worksheet ?? {};
  let { r: originRow, c: originColumn } = originOf(options.origin);
  const range: Range = { s: { c: FAR_AWAY, r: FAR_AWAY }, e: { c: 0, r: 0 } };
  if (sheet['!ref']) {
    const existing = safe_decode_range(sheet['!ref']);
    range.s = { ...existing.s };
    range.e = { c: Math.max(0, existing.e.c), r: Math.max(0, existing.e.r) };
    if (originRow === -1) range.e.r = originRow = existing.e.r + 1;
  } else {
    range.s = { c: 0, r: 0 };
    if (originRow === -1) originRow = 0;
  }
  let seen = false;
  data.forEach((row, rowOffset) => {
    if (!row) return;
    if (!Array.isArray(row)) throw invalidInput('aoa_to_sheet expects an array of arrays');
    const rowIndex = originRow + rowOffset;
    for (let columnOffset = 0; columnOffset < row.length; columnOffset++) {
      const value = row[columnOffset];
      if (value === undefined) continue;
      const columnIndex = originColumn + columnOffset;
      range.s.r = Math.min(range.s.r, rowIndex);
      range.s.c = Math.min(range.s.c, columnIndex);
      range.e.r = Math.max(range.e.r, rowIndex);
      range.e.c = Math.max(range.e.c, columnIndex);
      seen = true;
      const cell = aoaCell(value, options);
      if (!cell) continue;
      const address = encode_col(columnIndex) + (rowIndex + 1);
      const previous = sheet[address] as CellObject | undefined;
      if (previous?.z) cell.z = previous.z;
      sheet[address] = cell;
    }
  });
  if (seen && range.s.c < FAR_AWAY) sheet['!ref'] = encode_range(range);
  return sheet;
}

export const aoa_to_sheet = (data: unknown[][], options?: SheetAOAOpts): WorkSheet =>
  sheet_add_aoa(null, data, options);

const jsonCell = (
  value: unknown,
  existing: CellObject | undefined,
  options: JSON2SheetOpts
): [CellObject['t'], CellObject['v'], string] => {
  if (typeof value === 'number') return ['n', value, ''];
  if (typeof value === 'boolean') return ['b', value, ''];
  if (typeof value === 'string') return ['s', value, ''];
  if (value instanceof Date) {
    const date = options.UTC ? value : localToUtc(value);
    const z =
      existing?.z !== undefined && isDateFormat(existing.z)
        ? String(existing.z)
        : String(options.dateNF ?? DEFAULT_DATE_FORMAT);
    return options.cellDates ? ['d', date, z] : ['n', datenum(date), z];
  }
  if (value === null && options.nullError) return ['e', 0, ''];
  return ['z', value as undefined, ''];
};

export function sheet_add_json(
  worksheet: WorkSheet | null | undefined,
  rows: unknown[],
  options: JSON2SheetOpts = {}
): WorkSheet {
  const sheet: WorkSheet = worksheet ?? {};
  const offset = options.skipHeader ? 0 : 1;
  let { r: originRow, c: originColumn } = originOf(options.origin);
  const range: Range = {
    s: { c: 0, r: 0 },
    e: { c: originColumn, r: originRow + rows.length - 1 + offset },
  };
  if (sheet['!ref']) {
    const existing = safe_decode_range(sheet['!ref']);
    range.e.c = Math.max(range.e.c, existing.e.c);
    range.e.r = Math.max(range.e.r, existing.e.r);
    if (originRow === -1) {
      originRow = existing.e.r + 1;
      range.e.r = originRow + rows.length - 1 + offset;
    }
  } else if (originRow === -1) {
    originRow = 0;
    range.e.r = rows.length - 1 + offset;
  }
  const header = [...(options.header ?? [])];
  rows.forEach((row, rowOffset) => {
    for (const key of Object.keys(row ?? {})) {
      let column = header.indexOf(key);
      if (column === -1) column = header.push(key) - 1;
      const value = (row as Record<string, unknown>)[key];
      const address = encode_cell({ c: originColumn + column, r: originRow + rowOffset + offset });
      const existing = sheet[address] as CellObject | undefined;
      if (isCellObject(value)) {
        sheet[address] = value;
        continue;
      }
      const [type, cellValue, z] = jsonCell(value, existing, options);
      if (!existing) {
        sheet[address] = z ? { t: type, v: cellValue, z } : { t: type, v: cellValue };
      } else {
        existing.t = type;
        existing.v = cellValue;
        delete existing.w;
        if (z) existing.z = z;
      }
    }
  });
  range.e.c = Math.max(range.e.c, originColumn + header.length - 1);
  if (offset) {
    header.forEach((name, column) => {
      sheet[encode_cell({ c: originColumn + column, r: originRow })] = { t: 's', v: name };
    });
  }
  sheet['!ref'] = encode_range(range);
  return sheet;
}

export const json_to_sheet = (rows: unknown[], options?: JSON2SheetOpts): WorkSheet =>
  sheet_add_json(null, rows, options);
