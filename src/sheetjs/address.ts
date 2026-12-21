import { invalidInput } from '../core/errors';
import type { CellAddress, Range } from './types';

export const encode_row = (row: number): string => String(row + 1);

export const decode_row = (row: string): number => parseInt(row.replace(/\$(\d+)$/, '$1'), 10) - 1;

export const encode_col = (column: number): string => {
  if (column < 0) throw invalidInput(`invalid column ${column}`);
  let letters = '';
  for (let rest = column + 1; rest; rest = Math.floor((rest - 1) / 26)) {
    letters = String.fromCharCode(((rest - 1) % 26) + 65) + letters;
  }
  return letters;
};

export const decode_col = (column: string): number => {
  const letters = column.replace(/^\$([A-Z])/, '$1');
  let index = 0;
  for (let position = 0; position < letters.length; position++) {
    index = 26 * index + letters.charCodeAt(position) - 64;
  }
  return index - 1;
};

export const split_cell = (address: string): string[] =>
  address.replace(/(\$?[A-Z]*)(\$?\d*)/, '$1,$2').split(',');

export const decode_cell = (address: string): CellAddress => {
  let row = 0;
  let column = 0;
  for (let position = 0; position < address.length; position++) {
    const code = address.charCodeAt(position);
    if (code >= 48 && code <= 57) row = 10 * row + (code - 48);
    else if (code >= 65 && code <= 90) column = 26 * column + (code - 64);
  }
  return { c: column - 1, r: row - 1 };
};

export const encode_cell = (cell: CellAddress): string => {
  let letters = '';
  for (let rest = cell.c + 1; rest; rest = ((rest - 1) / 26) | 0) {
    letters = String.fromCharCode(((rest - 1) % 26) + 65) + letters;
  }
  return letters + (cell.r + 1);
};

export const decode_range = (range: string): Range => {
  const colon = range.indexOf(':');
  if (colon === -1) return { s: decode_cell(range), e: decode_cell(range) };
  return { s: decode_cell(range.slice(0, colon)), e: decode_cell(range.slice(colon + 1)) };
};

export function encode_range(range: Range): string;
export function encode_range(start: CellAddress | string, end: CellAddress | string): string;
export function encode_range(
  start: Range | CellAddress | string,
  end?: CellAddress | string
): string {
  if (end === undefined || typeof end === 'number') {
    const { s, e } = start as Range;
    return encode_range(s, e);
  }
  const first = typeof start === 'string' ? start : encode_cell(start as CellAddress);
  const last = typeof end === 'string' ? end : encode_cell(end);
  return first === last ? first : `${first}:${last}`;
}

const readLetters = (text: string, from: number): [number, number] => {
  let value = 0;
  let index = from;
  for (; index < text.length; index++) {
    const code = text.charCodeAt(index) - 64;
    if (code < 1 || code > 26) break;
    value = 26 * value + code;
  }
  return [value - 1, index];
};

const readDigits = (text: string, from: number): [number, number] => {
  let value = 0;
  let index = from;
  for (; index < text.length; index++) {
    const code = text.charCodeAt(index) - 48;
    if (code < 0 || code > 9) break;
    value = 10 * value + code;
  }
  return [value - 1, index];
};

export const safe_decode_range = (range: string): Range => {
  const [startColumn, afterColumn] = readLetters(range, 0);
  const [startRow, afterRow] = readDigits(range, afterColumn);
  const start = { c: startColumn, r: startRow };
  if (afterRow === range.length || range[afterRow] !== ':') return { s: start, e: { ...start } };
  const [endColumn, afterEndColumn] = readLetters(range, afterRow + 1);
  const [endRow] = readDigits(range, afterEndColumn);
  return { s: start, e: { c: endColumn, r: endRow } };
};
