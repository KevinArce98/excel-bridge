import { ExcelBridgeError } from '../core/errors';
import type { CellValue } from '../core/types';
import { checkedDelimiter } from './delimiter';

export interface CsvToRowsOptions {
  delimiter?: string;
  dynamicTyping?: boolean;
}

const NUMBER_FIELD = /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][-+]?\d+)?$/;

const typedField = (text: string): CellValue => {
  if (text === '') return null;
  const upper = text.toUpperCase();
  if (upper === 'TRUE') return true;
  if (upper === 'FALSE') return false;
  if (!NUMBER_FIELD.test(text)) return text;
  const number = Number(text);
  if (!Number.isFinite(number)) return text;
  return Number.isInteger(number) && !Number.isSafeInteger(number) ? text : number;
};

const isLineBreak = (char: string | undefined): boolean => char === '\r' || char === '\n';

export function csvToRows(
  text: string,
  { delimiter = ',', dynamicTyping = false }: CsvToRowsOptions = {}
): CellValue[][] {
  checkedDelimiter(delimiter);
  const source = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  const rows: string[][] = [];
  let row: string[] = [];
  let index = 0;

  while (index < source.length) {
    let field = '';
    if (source[index] === '"') {
      let cursor = index + 1;
      for (;;) {
        const quote = source.indexOf('"', cursor);
        if (quote < 0) {
          throw new ExcelBridgeError(
            'INVALID_FILE',
            `CSV record ${rows.length + 1} has a quoted field with no closing quote`
          );
        }
        field += source.slice(cursor, quote);
        if (source[quote + 1] !== '"') {
          cursor = quote + 1;
          break;
        }
        field += '"';
        cursor = quote + 2;
      }
      index = cursor;
    }
    let end = index;
    while (end < source.length && source[end] !== delimiter && !isLineBreak(source[end])) end++;
    row.push(field + source.slice(index, end));
    index = end;

    if (source[index] === delimiter) {
      index++;
      if (index === source.length) row.push('');
      continue;
    }
    rows.push(row);
    row = [];
    if (source[index] === '\r' && source[index + 1] === '\n') index++;
    index++;
  }
  if (row.length > 0) rows.push(row);

  return dynamicTyping ? rows.map(fields => fields.map(typedField)) : rows;
}
