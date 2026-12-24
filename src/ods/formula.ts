const ERROR_LITERAL = /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA)/iy;
const NAME_START = /[A-Za-z_\\\u00C0-\uFFFF]/;
const NAME = /[\w.\\?\u00C0-\uFFFF]*/y;
const NUMBER = /\d*\.?\d+(?:[eE][-+]?\d+)?/y;
const PLAIN_EXCEL_SHEET = /^[A-Za-z_][A-Za-z0-9_.]*$/;
const PLAIN_ODS_SHEET = /^[A-Za-z_][A-Za-z0-9_]*$/;
const REFERENCE_LIKE_NAME = /^(?:[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]?\d*|[Cc]\d*|TRUE|FALSE)$/i;
const EXCEL_REFERENCE =
  /(?:('(?:[^']|'')+'|[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*)(?::('(?:[^']|'')+'|[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*))?!)?(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})(?![\w.(!:\u00C0-\uFFFF])/y;
const OPEN_FORMULA_PREFIX = /^([A-Za-z][\w-]*):=?/;
const EXCEL_FUNCTION_PREFIX = /^_xlfn\.(?:_xlws\.)?/i;
const OPEN_FORMULA_FUNCTION_PREFIX = /^COM\.MICROSOFT\./i;

const stringEnd = (formula: string, start: number): number => {
  let index = start + 1;
  while (index < formula.length) {
    if (formula[index] === '"') {
      if (formula[index + 1] !== '"') return index + 1;
      index += 2;
    } else {
      index += 1;
    }
  }
  return formula.length;
};

const outsideQuotes = (text: string, separator: string): number[] => {
  const positions: number[] = [];
  let quoted = false;
  for (let index = 0; index < text.length; index++) {
    if (text[index] === "'") quoted = !quoted;
    else if (text[index] === separator && !quoted) positions.push(index);
  }
  return positions;
};

const unquote = (name: string): string =>
  name.length >= 2 && name.startsWith("'") && name.endsWith("'")
    ? name.slice(1, -1).replace(/''/g, "'")
    : name;

const quoteExcelSheets = (...names: string[]): string => {
  const joined = names.join(':');
  return names.every(name => PLAIN_EXCEL_SHEET.test(name) && !REFERENCE_LIKE_NAME.test(name))
    ? joined
    : `'${joined.replace(/'/g, "''")}'`;
};

const quoteOdsSheet = (name: string): string =>
  `$${PLAIN_ODS_SHEET.test(name) && !REFERENCE_LIKE_NAME.test(name) ? name : `'${name.replace(/'/g, "''")}'`}`;

const odsAddress = (part: string): { sheet: string; cell: string } | undefined => {
  const dot = outsideQuotes(part, '.').pop();
  if (dot === undefined) return undefined;
  const sheet = part.slice(0, dot).replace(/^\$/, '');
  return { sheet: unquote(sheet), cell: part.slice(dot + 1) };
};

const odsReferenceToExcel = (inner: string): string | undefined => {
  const colons = outsideQuotes(inner, ':');
  if (colons.length > 1 || outsideQuotes(inner, '#').some(at => inner[at - 1] === "'")) {
    return undefined;
  }
  const parts =
    colons.length === 0 ? [inner] : [inner.slice(0, colons[0]), inner.slice(colons[0] + 1)];
  const addresses = parts.map(odsAddress).filter(address => address !== undefined && address.cell);
  if (addresses.length !== parts.length) return undefined;
  const [first, second] = addresses as { sheet: string; cell: string }[];
  const cells = (addresses as { cell: string }[]).map(address => address.cell).join(':');
  if (!first.sheet) return cells;
  return !second?.sheet || second.sheet === first.sheet
    ? `${quoteExcelSheets(first.sheet)}!${cells}`
    : `${quoteExcelSheets(first.sheet, second.sheet)}!${cells}`;
};

const bracketEnd = (formula: string, start: number): number => {
  let quoted = false;
  for (let index = start + 1; index < formula.length; index++) {
    if (formula[index] === "'") quoted = !quoted;
    else if (formula[index] === ']' && !quoted) return index;
  }
  return -1;
};

const matchAt = (pattern: RegExp, text: string, index: number): string | undefined => {
  pattern.lastIndex = index;
  return pattern.exec(text)?.[0];
};

export const openFormulaToExcel = (source: string): string => {
  const prefix = OPEN_FORMULA_PREFIX.exec(source);
  const formula = prefix ? source.slice(prefix[0].length) : source.replace(/^=/, '');
  if (prefix && prefix[1].toLowerCase() === 'msoxl') return formula;
  let result = '';
  let arrayDepth = 0;
  let index = 0;
  while (index < formula.length) {
    const character = formula[index];
    if (character === '"') {
      const end = stringEnd(formula, index);
      result += formula.slice(index, end);
      index = end;
    } else if (character === '[') {
      const end = bracketEnd(formula, index);
      if (end < 0) {
        result += formula.slice(index);
        break;
      }
      result += odsReferenceToExcel(formula.slice(index + 1, end)) ?? formula.slice(index, end + 1);
      index = end + 1;
    } else if (character === '#') {
      const error = matchAt(ERROR_LITERAL, formula, index) ?? '#';
      result += error;
      index += error.length;
    } else if (NAME_START.test(character)) {
      const name = matchAt(NAME, formula, index) ?? character;
      index += name.length;
      if (formula[index] === '(') {
        const bare = name.replace(OPEN_FORMULA_FUNCTION_PREFIX, '');
        if (/^(?:TRUE|FALSE)$/i.test(bare) && formula[index + 1] === ')') {
          result += bare.toUpperCase();
          index += 2;
        } else {
          result += bare;
        }
      } else {
        result += name;
      }
    } else {
      if (character === '{') arrayDepth += 1;
      else if (character === '}') arrayDepth = Math.max(0, arrayDepth - 1);
      result +=
        character === ';' || character === '~'
          ? ','
          : character === '|' && arrayDepth > 0
            ? ';'
            : character === '!'
              ? formula[index + 1] === '[' && !/[\])]/.test(formula[index - 1] ?? '')
                ? '!'
                : ' '
              : character;
      index += 1;
    }
  }
  return result;
};

const excelReferenceToOds = (match: RegExpExecArray): string => {
  const [, firstSheet, lastSheet, area] = match;
  const [start, end] = area.toUpperCase().split(':');
  if (lastSheet !== undefined) {
    return `[${quoteOdsSheet(unquote(firstSheet))}.${start}:${quoteOdsSheet(unquote(lastSheet))}.${end ?? start}]`;
  }
  const sheet = firstSheet === undefined ? '' : quoteOdsSheet(unquote(firstSheet));
  return `[${sheet}.${start}${end === undefined ? '' : `:.${end}`}]`;
};

export const excelToOpenFormula = (formula: string): string => {
  let result = '';
  const calls: boolean[] = [];
  let arrayDepth = 0;
  let index = 0;
  while (index < formula.length) {
    const character = formula[index];
    if (character === '"') {
      const end = stringEnd(formula, index);
      result += formula.slice(index, end);
      index = end;
      continue;
    }
    if (character === "'" || character === '$' || /[\w\u00C0-\uFFFF]/.test(character)) {
      EXCEL_REFERENCE.lastIndex = index;
      const reference = EXCEL_REFERENCE.exec(formula);
      if (reference) {
        result += excelReferenceToOds(reference);
        index = EXCEL_REFERENCE.lastIndex;
        continue;
      }
    }
    if (/[\d.]/.test(character)) {
      const number = matchAt(NUMBER, formula, index) ?? character;
      result += number;
      index += number.length;
    } else if (NAME_START.test(character)) {
      const name = matchAt(NAME, formula, index) ?? character;
      index += name.length;
      if (formula[index] === '(') {
        result += name.replace(EXCEL_FUNCTION_PREFIX, 'COM.MICROSOFT.');
        calls.push(true);
        result += '(';
        index += 1;
      } else {
        result += /^(?:TRUE|FALSE)$/i.test(name) ? `${name.toUpperCase()}()` : name;
      }
    } else if (character === '#') {
      const error = matchAt(ERROR_LITERAL, formula, index) ?? '#';
      result += error;
      index += error.length;
    } else {
      if (character === '(') calls.push(false);
      else if (character === ')') calls.pop();
      else if (character === '{') arrayDepth += 1;
      else if (character === '}') arrayDepth = Math.max(0, arrayDepth - 1);
      result +=
        character === ','
          ? arrayDepth > 0 || calls[calls.length - 1]
            ? ';'
            : '~'
          : character === ';' && arrayDepth > 0
            ? '|'
            : character;
      index += 1;
    }
  }
  return `of:=${result}`;
};
