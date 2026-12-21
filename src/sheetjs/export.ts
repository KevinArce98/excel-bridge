import { decode_range, encode_col, encode_row, safe_decode_range } from './address';
import { ERROR_TEXT, format_cell, isDateFormat, numdate, utcToLocal } from './cells';
import type {
  CellObject,
  ColInfo,
  Range,
  RowInfo,
  Sheet2CSVOpts,
  Sheet2FormulaOpts,
  Sheet2HTMLOpts,
  Sheet2JSONOpts,
  WorkSheet,
} from './types';

type JsonRow = Record<string, unknown> | unknown[];

const cellAt = (sheet: WorkSheet, address: string): CellObject | undefined =>
  Object.prototype.hasOwnProperty.call(sheet, address)
    ? (sheet[address] as CellObject | undefined)
    : undefined;

const setOwn = (row: JsonRow, key: string | number, value: unknown): void => {
  if (key === '__proto__') {
    Object.defineProperty(row, key, {
      value,
      enumerable: true,
      writable: true,
      configurable: true,
    });
  } else {
    (row as Record<string | number, unknown>)[key] = value;
  }
};

const hiddenFlags =
  (entries: Array<ColInfo | RowInfo | null | undefined> | undefined, skip: boolean) =>
  (index: number): boolean =>
    skip && entries?.[index]?.hidden === true;

const SKIP = Symbol('skip');

const jsonValue = (cell: CellObject, options: Sheet2JSONOpts): unknown => {
  let value: unknown = cell.v;
  switch (cell.t) {
    case 'z':
      return value === null || value === undefined ? value : SKIP;
    case 'e':
      return value === 0 ? null : undefined;
    case 's':
    case 'b':
    case 'n':
      if (typeof value !== 'number' || !isDateFormat(cell.z)) return value;
      value = numdate(value);
      if (typeof value === 'number') return value;
      break;
    case 'd':
      break;
    default:
      return value;
  }
  return options.UTC || options.raw === false ? value : utcToLocal(new Date(value as Date));
};

const jsonRow = (
  sheet: WorkSheet,
  range: Range,
  rowIndex: number,
  columns: string[],
  asArray: boolean,
  keys: Array<string | number | undefined>,
  options: Sheet2JSONOpts
): { row: JsonRow; empty: boolean } => {
  const { defval } = options;
  const raw = options.raw || !Object.prototype.hasOwnProperty.call(options, 'raw');
  const row: JsonRow = asArray ? [] : {};
  if (!asArray) Object.defineProperty(row, '__rowNum__', { value: rowIndex, enumerable: false });
  let empty = true;
  const rowText = encode_row(rowIndex);
  for (let column = range.s.c; column <= range.e.c; column++) {
    const key = keys[column];
    const cell =
      columns[column] === undefined ? undefined : cellAt(sheet, columns[column] + rowText);
    if (!cell || cell.t === undefined) {
      if (defval !== undefined && key !== undefined) setOwn(row, key, defval);
      continue;
    }
    const value = jsonValue(cell, options);
    if (key === undefined || value === SKIP) continue;
    if (value === null || value === undefined) {
      if (cell.t === 'e' && value === null) setOwn(row, key, null);
      else if (defval !== undefined) setOwn(row, key, defval);
      else if (raw && value === null) setOwn(row, key, null);
      else continue;
    } else {
      const keepRaw =
        cell.t === 'n' && typeof options.rawNumbers === 'boolean' ? options.rawNumbers : raw;
      setOwn(row, key, keepRaw ? value : format_cell(cell, value, options));
      empty = false;
    }
  }
  return { row, empty };
};

const rangeFor = (sheet: WorkSheet, range: Sheet2JSONOpts['range']): Range => {
  const reference = sheet['!ref'] as string;
  if (typeof range === 'string') return safe_decode_range(range);
  if (typeof range === 'number') {
    const decoded = safe_decode_range(reference);
    decoded.s.r = range;
    return decoded;
  }
  return range ?? safe_decode_range(reference);
};

export function sheet_to_json<T = any>(sheet: WorkSheet, options: Sheet2JSONOpts = {}): T[] {
  if (
    sheet === null ||
    sheet === undefined ||
    sheet['!ref'] === undefined ||
    sheet['!ref'] === null
  )
    return [];
  const mode =
    options.header === 1 ? 1 : options.header === 'A' ? 2 : Array.isArray(options.header) ? 3 : 0;
  const range = rangeFor(sheet, options.range);
  const columnHidden = hiddenFlags(sheet['!cols'], options.skipHidden === true);
  const rowHidden = hiddenFlags(sheet['!rows'], options.skipHidden === true);
  const columns: string[] = [];
  const keys: Array<string | number | undefined> = [];
  const seen = new Map<string, number>();
  const headerRow = encode_row(range.s.r);

  for (let column = range.s.c; column <= range.e.c; column++) {
    if (columnHidden(column)) continue;
    columns[column] = encode_col(column);
    if (mode === 1) keys[column] = column - range.s.c;
    else if (mode === 2) keys[column] = columns[column];
    else if (mode === 3) keys[column] = (options.header as string[])[column - range.s.c];
    else {
      const cell =
        cellAt(sheet, columns[column] + headerRow) ?? ({ w: '__EMPTY', t: 's' } as CellObject);
      const text = format_cell(cell, null, options);
      let key = text;
      let counter = seen.get(text) ?? 0;
      if (!counter) seen.set(text, 1);
      else {
        do key = `${text}_${counter++}`;
        while (seen.get(key));
        seen.set(text, counter);
        seen.set(key, 1);
      }
      keys[column] = key;
    }
  }

  const rows: JsonRow[] = [];
  for (let rowIndex = range.s.r + (mode > 0 ? 0 : 1); rowIndex <= range.e.r; rowIndex++) {
    if (rowHidden(rowIndex)) continue;
    const { row, empty } = jsonRow(sheet, range, rowIndex, columns, mode === 1, keys, options);
    const keepBlank = mode === 1 ? options.blankrows !== false : options.blankrows === true;
    if (!empty || keepBlank) rows.push(row);
  }
  return rows as T[];
}

const csvRow = (
  sheet: WorkSheet,
  range: Range,
  rowIndex: number,
  columns: string[],
  fieldSeparator: string,
  recordSeparator: string,
  written: number,
  options: Sheet2CSVOpts
): string | null => {
  const fieldCode = fieldSeparator.charCodeAt(0);
  const recordCode = recordSeparator.charCodeAt(0);
  const fields: string[] = [];
  const rowText = encode_row(rowIndex);
  let empty = true;
  for (let column = range.s.c; column <= range.e.c; column++) {
    if (columns[column] === undefined) continue;
    const cell = cellAt(sheet, columns[column] + rowText);
    let text = '';
    if (cell && cell.v !== undefined && cell.v !== null) {
      empty = false;
      text = String(
        options.rawNumbers && cell.t === 'n' ? cell.v : format_cell(cell, null, options)
      );
      for (let index = 0; index < text.length; index++) {
        const code = text.charCodeAt(index);
        if (code === fieldCode || code === recordCode || code === 34 || options.forceQuotes) {
          text = `"${text.replace(/"/g, '""')}"`;
          break;
        }
      }
      if (text === 'ID' && written === 0 && fields.length === 0) text = '"ID"';
    } else if (cell && cell.f !== undefined && cell.f !== null && !cell.F) {
      empty = false;
      text = `=${cell.f}`;
      if (text.includes(',')) text = `"${text.replace(/"/g, '""')}"`;
    }
    fields.push(text);
  }
  if (options.strip) while (fields.length > 0 && fields[fields.length - 1] === '') fields.length--;
  if (options.blankrows === false && empty) return null;
  return fields.join(fieldSeparator);
};

export function sheet_to_csv(sheet: WorkSheet, options: Sheet2CSVOpts = {}): string {
  if (sheet === null || sheet === undefined || !sheet['!ref']) return '';
  const range = safe_decode_range(sheet['!ref']);
  const fieldSeparator = options.FS ?? ',';
  const recordSeparator = options.RS ?? '\n';
  const columnHidden = hiddenFlags(sheet['!cols'], options.skipHidden === true);
  const rowHidden = hiddenFlags(sheet['!rows'], options.skipHidden === true);
  const columns: string[] = [];
  for (let column = range.s.c; column <= range.e.c; column++) {
    if (!columnHidden(column)) columns[column] = encode_col(column);
  }
  let written = 0;
  let output = '';
  for (let rowIndex = range.s.r; rowIndex <= range.e.r; rowIndex++) {
    if (rowHidden(rowIndex)) continue;
    const row = csvRow(
      sheet,
      range,
      rowIndex,
      columns,
      fieldSeparator,
      recordSeparator,
      written,
      options
    );
    if (row === null) continue;
    if (row || options.blankrows !== false) output += (written++ ? recordSeparator : '') + row;
  }
  return output;
}

export const sheet_to_txt = (sheet: WorkSheet, options: Sheet2CSVOpts = {}): string =>
  sheet_to_csv(sheet, { ...options, FS: '\t', RS: '\n' });

const HTML_ENTITIES: Readonly<Record<string, string>> = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '"': '&quot;',
  "'": '&apos;',
};

export const escapeHtml = (text: string): string =>
  text
    .replace(/[&<>'"]/g, character => HTML_ENTITIES[character])
    .replace(/\n/g, '<br/>')
    .replace(
      /[\u0000-\u001f]/g,
      character => `&#x${character.charCodeAt(0).toString(16).padStart(4, '0')};`
    );

const tag = (name: string, content: string, attributes: Record<string, string | number>): string =>
  `<${name}${Object.entries(attributes)
    .map(([key, value]) => ` ${key}="${value}"`)
    .join('')}${/(^\s|\s$|\n)/.test(content) ? ' xml:space="preserve"' : ''}>${content}</${name}>`;

const HTML_BEGIN =
  '<html><head><meta charset="utf-8"/><title>SheetJS Table Export</title></head><body>';
const HTML_END = '</body></html>';

const htmlRow = (
  sheet: WorkSheet,
  range: Range,
  rowIndex: number,
  options: Sheet2HTMLOpts
): string => {
  const merges = sheet['!merges'] ?? [];
  const cells: string[] = [];
  for (let column = range.s.c; column <= range.e.c; column++) {
    let rowSpan = 0;
    let columnSpan = 0;
    for (const merge of merges) {
      if (merge.s.r > rowIndex || merge.s.c > column || merge.e.r < rowIndex || merge.e.c < column)
        continue;
      if (merge.s.r < rowIndex || merge.s.c < column) {
        rowSpan = -1;
        break;
      }
      rowSpan = merge.e.r - merge.s.r + 1;
      columnSpan = merge.e.c - merge.s.c + 1;
      break;
    }
    if (rowSpan < 0) continue;
    const address = encode_col(column) + encode_row(rowIndex);
    let cell = cellAt(sheet, address);
    if (cell && cell.t === 'n' && typeof cell.v === 'number' && !Number.isFinite(cell.v)) {
      cell = Number.isNaN(cell.v)
        ? { t: 'e', v: 0x24, w: ERROR_TEXT[0x24] }
        : { t: 'e', v: 0x07, w: ERROR_TEXT[0x07] };
    }
    let content =
      cell && cell.v !== undefined && cell.v !== null
        ? cell.h || escapeHtml(cell.w || (format_cell(cell), cell.w) || '')
        : '';
    const attributes: Record<string, string | number> = {};
    if (rowSpan > 1) attributes.rowspan = rowSpan;
    if (columnSpan > 1) attributes.colspan = columnSpan;
    if (options.editable) content = `<span contenteditable="true">${content}</span>`;
    else if (cell) {
      attributes['data-t'] = cell.t || 'z';
      if (cell.v !== undefined && cell.v !== null) {
        attributes['data-v'] = escapeHtml(
          cell.v instanceof Date ? cell.v.toISOString() : String(cell.v)
        );
      }
      if (cell.z !== undefined && cell.z !== null)
        attributes['data-z'] = escapeHtml(String(cell.z));
      const target = cell.l?.Target ?? '#';
      if (cell.l && target[0] !== '#') content = `<a href="${escapeHtml(target)}">${content}</a>`;
    }
    attributes.id = `${escapeHtml(options.id || 'sjs')}-${address}`;
    cells.push(tag('td', content, attributes));
  }
  return `<tr>${cells.join('')}</tr>`;
};

export function sheet_to_html(sheet: WorkSheet, options: Sheet2HTMLOpts = {}): string {
  const header = options.header ?? HTML_BEGIN;
  const footer = options.footer ?? HTML_END;
  const range = decode_range(sheet['!ref'] || 'A1');
  let output = `${header}<table${options.id ? ` id="${escapeHtml(options.id)}"` : ''}>`;
  if (sheet['!ref']) {
    for (let rowIndex = range.s.r; rowIndex <= range.e.r; rowIndex++) {
      output += htmlRow(sheet, range, rowIndex, options);
    }
  }
  return `${output}</table>${footer}`;
}

export function sheet_to_formulae(sheet: WorkSheet, options: Sheet2FormulaOpts = {}): string[] {
  if (sheet === null || sheet === undefined || !sheet['!ref']) return [];
  const range = safe_decode_range(sheet['!ref']);
  const commands: string[] = [];
  for (let rowIndex = range.s.r; rowIndex <= range.e.r; rowIndex++) {
    const rowText = encode_row(rowIndex);
    for (let column = range.s.c; column <= range.e.c; column++) {
      let address = encode_col(column) + rowText;
      const cell = cellAt(sheet, address);
      if (cell === undefined) continue;
      let value = '';
      if (cell.F !== undefined && cell.F !== null) {
        address = cell.F.includes(':') ? cell.F : `${cell.F}:${cell.F}`;
        if (!cell.f) continue;
      }
      if (cell.f !== undefined && cell.f !== null) value = cell.f;
      else if (options.values === false || cell.t === 'z') continue;
      else if (cell.t === 'n' && cell.v !== undefined && cell.v !== null) value = String(cell.v);
      else if (cell.t === 'b') value = cell.v ? 'TRUE' : 'FALSE';
      else if (cell.w !== undefined) value = `'${cell.w}`;
      else if (cell.v === undefined) continue;
      else if (cell.t === 's') value = `'${String(cell.v)}`;
      else value = String(cell.v);
      commands.push(`${address}=${value}`);
    }
  }
  return commands;
}
