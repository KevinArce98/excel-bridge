const MAX_COLUMN = 16384;
const MAX_ROW = 1048576;

const REFERENCE =
  /(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?![A-Za-z0-9_(.!?\[])|(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(.!?\[])|(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6})(?![A-Za-z0-9_(.!?\[])/g;

const NAME_CHARACTER = /[A-Za-z0-9_.\\?]/;

const SHEET_QUALIFIER = /([A-Za-z0-9_.\\]+(?::[A-Za-z0-9_.\\]+)?!)/;

const columnLetterToIndex = (letters: string): number => {
  let index = 0;
  for (let position = 0; position < letters.length; position++) {
    index = index * 26 + (letters.charCodeAt(position) - 64);
  }
  return index - 1;
};

const indexToColumnLetter = (index: number): string => {
  let letters = '';
  for (let remaining = index + 1; remaining > 0; remaining = Math.floor((remaining - 1) / 26)) {
    letters = String.fromCharCode(65 + ((remaining - 1) % 26)) + letters;
  }
  return letters;
};

const shiftColumn = (letters: string, absolute: string, offset: number): string | undefined => {
  if (absolute) return `$${letters.toUpperCase()}`;
  const index = columnLetterToIndex(letters.toUpperCase()) + offset;
  return index >= 0 && index < MAX_COLUMN ? indexToColumnLetter(index) : undefined;
};

const shiftRow = (row: string, absolute: string, offset: number): string | undefined => {
  if (absolute) return `$${row}`;
  const shifted = Number(row) + offset;
  return shifted >= 1 && shifted <= MAX_ROW ? String(shifted) : undefined;
};

const shiftReferences = (segment: string, rowOffset: number, columnOffset: number): string =>
  segment.replace(REFERENCE, (match, ...groups: string[]) => {
    const offset = groups[12] as unknown as number;
    const source = groups[13] as unknown as string;
    if (offset > 0 && NAME_CHARACTER.test(source[offset - 1])) return match;
    const [c$, column, r$, row, a$, fromColumn, b$, toColumn, d$, fromRow, e$, toRow] = groups;
    if (column !== undefined) {
      const shiftedColumn = shiftColumn(column, c$, columnOffset);
      const shiftedRow = shiftRow(row, r$, rowOffset);
      return shiftedColumn && shiftedRow ? `${shiftedColumn}${shiftedRow}` : '#REF!';
    }
    if (fromColumn !== undefined) {
      const first = shiftColumn(fromColumn, a$, columnOffset);
      const last = shiftColumn(toColumn, b$, columnOffset);
      return first && last ? `${first}:${last}` : '#REF!';
    }
    const first = shiftRow(fromRow, d$, rowOffset);
    const last = shiftRow(toRow, e$, rowOffset);
    return first && last ? `${first}:${last}` : '#REF!';
  });

const shiftSegment = (segment: string, rowOffset: number, columnOffset: number): string =>
  segment
    .split(SHEET_QUALIFIER)
    .map((piece, index) =>
      index % 2 === 1 ? piece : shiftReferences(piece, rowOffset, columnOffset)
    )
    .join('');

const closingBracket = (formula: string, open: number): number => {
  let depth = 0;
  for (let index = open; index < formula.length; index++) {
    if (formula[index] === '[') depth++;
    else if (formula[index] === ']' && --depth === 0) return index;
  }
  return formula.length - 1;
};

export const shiftFormula = (formula: string, rowOffset: number, columnOffset: number): string => {
  if (rowOffset === 0 && columnOffset === 0) return formula;
  let result = '';
  let segmentStart = 0;
  let index = 0;
  while (index < formula.length) {
    const character = formula[index];
    if (character === '"' || character === "'") {
      result += shiftSegment(formula.slice(segmentStart, index), rowOffset, columnOffset);
      let end = index + 1;
      while (end < formula.length) {
        if (formula[end] === character) {
          if (formula[end + 1] === character) end += 2;
          else break;
        } else {
          end++;
        }
      }
      result += formula.slice(index, end + 1);
      index = end + 1;
      segmentStart = index;
    } else if (character === '[') {
      result += shiftSegment(formula.slice(segmentStart, index), rowOffset, columnOffset);
      const end = closingBracket(formula, index);
      result += formula.slice(index, end + 1);
      index = end + 1;
      segmentStart = index;
    } else {
      index++;
    }
  }
  return result + shiftSegment(formula.slice(segmentStart), rowOffset, columnOffset);
};
