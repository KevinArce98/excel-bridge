import type { ParsedCell, ParsedSheet } from '../reader';
import { checkedDelimiter } from './delimiter';

export interface SheetToCsvOptions {
  delimiter?: string;
  lineEnding?: string;
  bom?: boolean;
  escapeFormulas?: boolean;
}

const FORMULA_TRIGGER = /^[=+\-@\t\r]/;

const pad = (value: number): string => String(value).padStart(2, '0');

const dateText = (date: Date): string => {
  const day = `${String(date.getFullYear()).padStart(4, '0')}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
  const hasTime =
    date.getHours() || date.getMinutes() || date.getSeconds() || date.getMilliseconds();
  return hasTime
    ? `${day}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
    : day;
};

const cellText = (cell: ParsedCell | undefined, escapeFormulas: boolean): string => {
  if (!cell) return '';
  switch (cell.type) {
    case 'empty':
      return '';
    case 'boolean':
      return cell.value ? 'TRUE' : 'FALSE';
    case 'date':
      return dateText(cell.value);
    case 'number':
      return String(cell.value);
    case 'string':
      return escapeFormulas && FORMULA_TRIGGER.test(cell.value) ? `'${cell.value}` : cell.value;
    default:
      return String(cell.value);
  }
};

const quoteField = (text: string, delimiter: string): string =>
  text.includes(delimiter) || /["\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;

export function sheetToCsv(
  sheet: Pick<ParsedSheet, 'data'>,
  {
    delimiter = ',',
    lineEnding = '\r\n',
    bom = false,
    escapeFormulas = false,
  }: SheetToCsvOptions = {}
): string {
  checkedDelimiter(delimiter);
  const rows = Array.from(sheet.data, row => row ?? []);
  const width = rows.reduce((widest, row) => Math.max(widest, row.length), 0);
  const lines = rows.map(row => {
    const line = Array.from({ length: width }, (_, column) =>
      quoteField(cellText(row[column], escapeFormulas), delimiter)
    ).join(delimiter);
    return line === '' && width === 1 ? '""' : line;
  });
  return (bom ? '﻿' : '') + lines.join(lineEnding);
}
