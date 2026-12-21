import {
  EXCEL_LIMITS,
  excelSerialToDate,
  isDate,
  parseIsoDate,
  validateColIndex,
  validateRowIndex,
} from '../core/date-utils';
import { shiftFormula } from './shared-formulas';
import type { ParsedCell, ParsedRow, ParsedStringCell } from './index';
import type { XmlTree } from './xml';
import type { RichTextRun } from '../core/types';

export interface SharedFormulaMaster {
  formula: string;
  row: number;
  column: number;
}

export interface DateContext {
  dateStyles: Set<number>;
  date1904: boolean;
}

export const toArray = <T>(value: T | T[] | undefined): T[] => {
  if (value === undefined || value === null) return [];
  return Array.isArray(value) ? value : [value];
};

export const extractText = (t: any): string => {
  if (t == null) return '';
  if (typeof t === 'object') {
    return t['#text'] !== undefined ? String(t['#text']) : '';
  }
  return String(t);
};

const CHARACTER_ESCAPE = /_x([0-9A-Fa-f]{4})_/g;

export const decodeEscapes = (text: string): string =>
  text.includes('_x')
    ? text.replace(CHARACTER_ESCAPE, (_, code: string) => String.fromCharCode(parseInt(code, 16)))
    : text;

export interface RichString {
  text: string;
  richText: RichTextRun[];
}

export type SharedString = string | RichString;

const DISABLED_TOGGLE_VALUES = new Set(['0', 'false', 'none']);

export const isToggleOn = (element: unknown): boolean => {
  if (element === undefined || element === null) return false;
  const value = typeof element === 'object' ? (element as XmlTree).val : undefined;
  return value === undefined || !DISABLED_TOGGLE_VALUES.has(String(value));
};

export const argbToHex = (argb: string): string => `#${argb.length === 8 ? argb.slice(2) : argb}`;

const runOf = (run: XmlTree | undefined): RichTextRun => {
  const parsed: RichTextRun = { text: decodeEscapes(extractText(run?.t)) };
  const properties = run?.rPr;
  if (!properties || typeof properties !== 'object') return parsed;
  if (isToggleOn(properties.b)) parsed.bold = true;
  if (isToggleOn(properties.i)) parsed.italic = true;
  if (isToggleOn(properties.u)) parsed.underline = true;
  if (isToggleOn(properties.strike)) parsed.strike = true;
  if (properties.color?.rgb !== undefined) parsed.color = argbToHex(String(properties.color.rgb));
  const size = Number(properties.sz?.val);
  if (size > 0) parsed.fontSize = size;
  if (properties.rFont?.val !== undefined) parsed.fontName = String(properties.rFont.val);
  return parsed;
};

export const sharedStringOf = (item: XmlTree | string | undefined): SharedString => {
  const text = extractStringItem(item);
  return typeof item === 'object' && item.t === undefined && item.r !== undefined
    ? { text, richText: toArray(item.r).map(runOf) }
    : text;
};

const stringCell = (
  base: Pick<ParsedStringCell, 'coordinate' | 'rowIndex' | 'columnIndex'>,
  shared: SharedString
): ParsedStringCell =>
  typeof shared === 'string'
    ? { ...base, type: 'string', value: shared }
    : {
        ...base,
        type: 'string',
        value: shared.text,
        richText: shared.richText.map(run => ({ ...run })),
      };

export const extractStringItem = (item: any): string => {
  if (item == null) return '';
  if (typeof item === 'string') return decodeEscapes(item);

  if (item.t !== undefined) {
    return decodeEscapes(extractText(item.t));
  }
  if (item.r !== undefined) {
    return decodeEscapes(
      toArray(item.r)
        .map((run: any) => extractText(run?.t))
        .join('')
    );
  }
  return '';
};

export const columnLetterToIndex = (letters: string): number => {
  let index = 0;
  for (let i = 0; i < letters.length; i++) {
    index = index * 26 + (letters.charCodeAt(i) - 64);
  }
  return index - 1;
};

export const columnIndexToLetter = (index: number): string => {
  let letter = '';
  let num = index + 1;
  while (num > 0) {
    const remainder = (num - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    num = Math.floor((num - 1) / 26);
  }
  return letter;
};

const STRING_TYPES = new Set(['s', 'str', 'e', 'b']);

const withFormula = <T extends ParsedCell>(cell: T, formula: string): T => {
  if (formula) cell.formula = formula;
  return cell;
};

const cellFormula = (
  element: unknown,
  rowIndex: number,
  columnIndex: number,
  sharedFormulas: Map<string, SharedFormulaMaster>
): string => {
  if (element === undefined) return '';
  const text = extractText(element);
  const attributes = typeof element === 'object' && element !== null ? (element as XmlTree) : {};
  if (attributes.t !== 'shared' || attributes.si === undefined) return text;
  const groupId = String(attributes.si);
  if (text) {
    sharedFormulas.set(groupId, { formula: text, row: rowIndex, column: columnIndex });
    return text;
  }
  const master = sharedFormulas.get(groupId);
  return master
    ? shiftFormula(master.formula, rowIndex - master.row, columnIndex - master.column)
    : '';
};

export const parseCell = (
  cell: any,
  rowIndex: number,
  previousColumn: number,
  sharedStrings: SharedString[],
  dates: DateContext,
  sharedFormulas: Map<string, SharedFormulaMaster>
): ParsedCell => {
  const declaredColumn = columnLetterToIndex(
    String(cell.r ?? '')
      .replace(/\d+/g, '')
      .toUpperCase()
  );
  const columnIndex = declaredColumn >= 0 ? declaredColumn : previousColumn + 1;
  if (columnIndex >= EXCEL_LIMITS.MAX_COLS) validateColIndex(columnIndex);
  const coordinate = `${columnIndexToLetter(columnIndex)}${rowIndex + 1}`;
  const styleIndex = cell.s !== undefined ? Number(cell.s) : undefined;
  const formula = cellFormula(cell.f, rowIndex, columnIndex, sharedFormulas);
  const base = { coordinate, rowIndex, columnIndex };

  if (cell.t === 'inlineStr' || (cell.t === undefined && cell.is !== undefined)) {
    return withFormula(stringCell(base, sharedStringOf(cell.is)), formula);
  }

  const raw = cell.v === undefined ? undefined : extractText(cell.v);
  if (raw === undefined || (raw === '' && !STRING_TYPES.has(cell.t))) {
    return withFormula({ ...base, type: 'empty', value: null }, formula);
  }

  if (cell.t === 'b') return withFormula({ ...base, type: 'boolean', value: raw === '1' }, formula);
  if (cell.t === 's') {
    return withFormula(stringCell(base, sharedStrings[parseInt(raw, 10)] ?? ''), formula);
  }
  if (cell.t === 'str') {
    return withFormula({ ...base, type: 'string', value: decodeEscapes(raw) }, formula);
  }
  if (cell.t === 'e') return withFormula({ ...base, type: 'error', value: String(raw) }, formula);

  if (cell.t === 'd') {
    const date = parseIsoDate(raw);
    return withFormula(
      date ? { ...base, type: 'date', value: date } : { ...base, type: 'string', value: raw },
      formula
    );
  }

  const num = raw.trim() === '' ? NaN : Number(raw);
  if (!Number.isFinite(num)) {
    return withFormula({ ...base, type: 'error', value: '#NUM!' }, formula);
  }

  if (styleIndex !== undefined && dates.dateStyles.has(styleIndex)) {
    const date = excelSerialToDate(num, dates.date1904);
    if (isDate(date)) return withFormula({ ...base, type: 'date', value: date }, formula);
  }
  return withFormula({ ...base, type: 'number', value: num }, formula);
};

export const rowIndexOf = (rowElement: XmlTree, previousRow: number): number => {
  const declaredRow = parseInt(rowElement.r, 10) - 1;
  const rowIndex = declaredRow >= 0 ? declaredRow : previousRow + 1;
  if (rowIndex >= EXCEL_LIMITS.MAX_ROWS) validateRowIndex(rowIndex);
  return rowIndex;
};

export const padRow = (rowData: ParsedRow, rowIndex: number): void => {
  for (let c = 0; c < rowData.length; c++) {
    rowData[c] ??= {
      value: null,
      type: 'empty',
      coordinate: `${columnIndexToLetter(c)}${rowIndex + 1}`,
      rowIndex,
      columnIndex: c,
    };
  }
};
