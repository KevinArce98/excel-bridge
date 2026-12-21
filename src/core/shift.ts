import { columnLetterToIndex, formatRange, indexToColumnLetter, parseRange } from './cell-ref';
import type { CellRange } from './cell-ref';
import { EXCEL_LIMITS } from './date-utils';

export type GridAxis = 'row' | 'col';

export interface GridShift {
  sheet: string;
  axis: GridAxis;
  index: number;
  count: number;
  duplicate?: boolean;
}

export type Span = [number, number];

interface ReferencePart {
  row?: number;
  col?: number;
  rowAbsolute: boolean;
  colAbsolute: boolean;
}

export interface FormulaReference {
  sheet?: string | null;
  start: ReferencePart;
  end?: ReferencePart;
}

const CELL_PART = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
const COLUMN_PART = /^(\$?)([A-Za-z]{1,3})$/;
const ROW_PART = /^(\$?)(\d{1,7})$/;
const ERROR_TOKEN = /^#[A-Za-z0-9_/]*[!?]?/;
const WORD_CHARACTER = /[\p{L}\p{N}_.\\?$]/u;
const NOT_A_SHEET_NAME = /[[\]:]/;

export const lastIndexOf = (axis: GridAxis): number =>
  (axis === 'row' ? EXCEL_LIMITS.MAX_ROWS : EXCEL_LIMITS.MAX_COLS) - 1;

export const isSameSheet = (a: string, b: string): boolean => a.toUpperCase() === b.toUpperCase();

export const shiftSpan = (
  start: number,
  end: number,
  shift: GridShift,
  grows = true
): Span | undefined => {
  const { index, count } = shift;
  if (count < 0) {
    const lastRemoved = index - count - 1;
    if (end < index) return [start, end];
    if (start > lastRemoved) return [start + count, end + count];
    if (start >= index && end <= lastRemoved) return undefined;
    return [Math.min(start, index), end > lastRemoved ? end + count : index - 1];
  }
  let span: Span = [start, end];
  if (start >= index) span = [start + count, end + count];
  else if (grows && (end >= index || (shift.duplicate && end === index - 1))) {
    span = [start, end + count];
  }
  const last = lastIndexOf(shift.axis);
  return span[0] > last ? undefined : [span[0], Math.min(span[1], last)];
};

export const shiftIndex = (index: number, shift: GridShift): number | undefined =>
  shiftSpan(index, index, shift, false)?.[0];

export const shiftRange = (
  range: CellRange,
  shift: GridShift,
  grows = true
): CellRange | undefined => {
  const axis = shift.axis;
  const span = shiftSpan(range.start[axis], range.end[axis], shift, grows);
  return (
    span && {
      start: { ...range.start, [axis]: span[0] },
      end: { ...range.end, [axis]: span[1] },
    }
  );
};

export const shiftRangeText = (
  range: string,
  shift: GridShift,
  grows = true
): string | undefined => {
  const shifted = shiftRange(parseRange(range), shift, grows);
  return shifted && formatRange(shifted);
};

export const shiftSqref = (sqref: string, shift: GridShift, grows = true): string | undefined => {
  const ranges = sqref
    .trim()
    .split(/\s+/)
    .flatMap(range => shiftRangeText(range, shift, grows) ?? []);
  return ranges.length ? ranges.join(' ') : undefined;
};

const inGrid = (value: number, axis: GridAxis): boolean => value >= 0 && value <= lastIndexOf(axis);

const readPart = (word: string): ReferencePart | undefined => {
  const cell = CELL_PART.exec(word);
  const column = cell ? undefined : COLUMN_PART.exec(word);
  const row = cell || column ? undefined : ROW_PART.exec(word);
  const part: ReferencePart = { rowAbsolute: false, colAbsolute: false };
  if (cell || column) {
    const match = (cell ?? column) as RegExpExecArray;
    part.colAbsolute = match[1] === '$';
    part.col = columnLetterToIndex(match[2].toUpperCase());
  }
  if (cell || row) {
    part.rowAbsolute = (cell ? cell[3] : (row as RegExpExecArray)[1]) === '$';
    part.row = Number(cell ? cell[4] : (row as RegExpExecArray)[2]) - 1;
  }
  const valid =
    (part.col !== undefined || part.row !== undefined) &&
    (part.col === undefined || inGrid(part.col, 'col')) &&
    (part.row === undefined || inGrid(part.row, 'row'));
  return valid ? part : undefined;
};

const sameKind = (a: ReferencePart, b: ReferencePart): boolean =>
  (a.row === undefined) === (b.row === undefined) &&
  (a.col === undefined) === (b.col === undefined);

const isCell = (part: ReferencePart): boolean => part.row !== undefined && part.col !== undefined;

const formatPart = (part: ReferencePart): string =>
  (part.col === undefined ? '' : `${part.colAbsolute ? '$' : ''}${indexToColumnLetter(part.col)}`) +
  (part.row === undefined ? '' : `${part.rowAbsolute ? '$' : ''}${part.row + 1}`);

export const formatReference = ({ start, end }: FormulaReference): string =>
  end ? `${formatPart(start)}:${formatPart(end)}` : formatPart(start);

const closingQuote = (text: string, open: number): number => {
  const quote = text[open];
  let index = open + 1;
  while (index < text.length) {
    if (text[index] !== quote) index++;
    else if (text[index + 1] === quote) index += 2;
    else return index + 1;
  }
  return text.length;
};

const closingBracket = (text: string, open: number): number => {
  let depth = 0;
  for (let index = open; index < text.length; index++) {
    if (text[index] === '[') depth++;
    else if (text[index] === ']' && --depth === 0) return index + 1;
  }
  return text.length;
};

const wordEnd = (text: string, from: number): number => {
  let index = from;
  while (index < text.length && WORD_CHARACTER.test(text[index])) index++;
  return index;
};

export const rewriteReferences = (
  formula: string,
  visit: (reference: FormulaReference) => string | undefined
): string => {
  let output = '';
  let index = 0;
  let sheet: string | null | undefined;
  let afterBracket = false;
  const emit = (reference: FormulaReference, text: string) => {
    output += visit(reference) ?? text;
  };

  while (index < formula.length) {
    const character = formula[index];
    const qualifier = sheet;
    const external = afterBracket;
    sheet = undefined;
    afterBracket = false;

    if (character === '"' || character === "'") {
      const end = closingQuote(formula, index);
      if (character === "'" && formula[end] === '!') {
        const name = formula.slice(index + 1, end - 1).replace(/''/g, "'");
        sheet = NOT_A_SHEET_NAME.test(name) ? null : name;
        output += formula.slice(index, end + 1);
        index = end + 1;
      } else {
        output += formula.slice(index, end);
        index = end;
      }
      continue;
    }
    if (character === '[') {
      const end = closingBracket(formula, index);
      output += formula.slice(index, end);
      index = end;
      afterBracket = true;
      continue;
    }
    if (character === '#') {
      const token = (ERROR_TOKEN.exec(formula.slice(index, index + 16)) as RegExpExecArray)[0];
      output += token;
      index += token.length;
      if (token.endsWith('!')) sheet = null;
      continue;
    }
    if (!WORD_CHARACTER.test(character)) {
      output += character;
      index++;
      continue;
    }

    const end = wordEnd(formula, index);
    const word = formula.slice(index, end);
    if (formula[end] === '!') {
      sheet = external ? null : word;
      output += `${word}!`;
      index = end + 1;
      continue;
    }
    const first = readPart(word);
    if (formula[end] === ':') {
      const secondEnd = wordEnd(formula, end + 1);
      const secondWord = formula.slice(end + 1, secondEnd);
      if (formula[secondEnd] === '!') {
        sheet = null;
        output += formula.slice(index, secondEnd + 1);
        index = secondEnd + 1;
        continue;
      }
      const second = readPart(secondWord);
      if (first && second && sameKind(first, second) && formula[secondEnd] !== '(') {
        emit({ sheet: qualifier, start: first, end: second }, formula.slice(index, secondEnd));
        index = secondEnd;
        continue;
      }
    }
    if (first && isCell(first) && formula[end] !== '(') {
      emit({ sheet: qualifier, start: first }, word);
    } else {
      output += word;
    }
    index = end;
  }
  return output;
};

const targetsSheet = (reference: FormulaReference, shift: GridShift, host?: string): boolean => {
  const target = reference.sheet === undefined ? host : reference.sheet;
  return typeof target === 'string' && isSameSheet(target, shift.sheet);
};

export const shiftReference = (
  reference: FormulaReference,
  shift: GridShift
): string | undefined => {
  const axis = shift.axis;
  const { start } = reference;
  const end = reference.end ?? start;
  const first = start[axis];
  const last = end[axis];
  if (first === undefined || last === undefined) return undefined;
  const span = shiftSpan(Math.min(first, last), Math.max(first, last), shift, !!reference.end);
  if (!span) return '#REF!';
  const [newFirst, newLast] = first <= last ? span : [span[1], span[0]];
  if (newFirst === first && newLast === last) return undefined;
  return formatReference({
    start: { ...start, [axis]: newFirst },
    ...(reference.end ? { end: { ...end, [axis]: newLast } } : {}),
  });
};

export const shiftFormula = (formula: string, shift: GridShift, host?: string): string =>
  rewriteReferences(formula, reference =>
    targetsSheet(reference, shift, host) ? shiftReference(reference, shift) : undefined
  );

const translatePart = (
  part: ReferencePart,
  rows: number,
  cols: number
): ReferencePart | undefined => {
  const moved = { ...part };
  if (part.row !== undefined && !part.rowAbsolute) moved.row = part.row + rows;
  if (part.col !== undefined && !part.colAbsolute) moved.col = part.col + cols;
  const valid =
    (moved.row === undefined || inGrid(moved.row, 'row')) &&
    (moved.col === undefined || inGrid(moved.col, 'col'));
  return valid ? moved : undefined;
};

export const translateFormula = (formula: string, rows: number, cols: number): string =>
  rows === 0 && cols === 0
    ? formula
    : rewriteReferences(formula, reference => {
        const start = translatePart(reference.start, rows, cols);
        const end = reference.end && translatePart(reference.end, rows, cols);
        if (!start || (reference.end && !end)) return '#REF!';
        return formatReference({ start, ...(end ? { end } : {}) });
      });
