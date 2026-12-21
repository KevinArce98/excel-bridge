import { columnLetterToIndex } from '../core/cell-ref';
import { ERROR_CODES } from './error-codes';
import { functionSignature } from './function-signatures';
import type { FunctionSignature, OperandClass } from './function-signatures';

export interface EncodingBook {
  sheetIndex: (name: string) => number | undefined;
  nameIndex: (name: string) => number | undefined;
  referenceIndex: (firstSheet: number, lastSheet: number) => number;
}

export interface EncodedFormula {
  tokens: Uint8Array;
  extra: Uint8Array;
}

interface Cell {
  row: number;
  column: number;
  rowAbsolute: boolean;
  columnAbsolute: boolean;
}

type ArrayItem = number | string | boolean | { error: number };

type Node =
  | { kind: 'number'; value: number }
  | { kind: 'string'; value: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; code: number }
  | { kind: 'missing' }
  | { kind: 'array'; rows: ArrayItem[][] }
  | { kind: 'reference'; sheets?: [number, number]; first?: Cell; last?: Cell }
  | { kind: 'name'; index: number }
  | { kind: 'function'; signature: FunctionSignature; args: Node[] }
  | { kind: 'unary'; operator: string; operand: Node }
  | { kind: 'percent'; operand: Node }
  | { kind: 'binary'; operator: string; left: Node; right: Node }
  | { kind: 'paren'; inner: Node };

const LAST_ROW = 0xffff;
const LAST_COLUMN = 0xff;
const MAX_STRING_LENGTH = 255;
const MAX_FORMULA_BYTES = 1800;

const BINARY_CODES: Record<string, number> = {
  '+': 0x03,
  '-': 0x04,
  '*': 0x05,
  '/': 0x06,
  '^': 0x07,
  '&': 0x08,
  '<': 0x09,
  '<=': 0x0a,
  '=': 0x0b,
  '>=': 0x0c,
  '>': 0x0d,
  '<>': 0x0e,
  ' ': 0x0f,
  ',': 0x10,
  ':': 0x11,
};

const OPERATOR_LEVELS = [['=', '<>', '<=', '>=', '<', '>'], ['&'], ['+', '-'], ['*', '/'], ['^']];

let errorLiterals: Array<readonly [string, number]> | undefined;

const errorLiteralList = () =>
  (errorLiterals ??= Object.entries(ERROR_CODES)
    .filter(([, text]) => text !== '#GETTING_DATA')
    .map(([code, text]) => [text, Number(code)] as const));

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.(!])/;
const AREA = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}):(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.(!])/;
const COLUMNS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w.(!])/;
const ROWS = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w.(!])/;
const NUMBER = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/;
const SHEET =
  /^([A-Za-z_\u00a1-\uffff][\w.\u00a1-\uffff]*(?::[A-Za-z_\u00a1-\uffff][\w.\u00a1-\uffff]*)?)!/;
const FUNCTION = /^([A-Za-z_][\w.]*)\s*\(/;
const BOOLEAN = /^(TRUE|FALSE)(?![\w.(])/i;
const NAME = /^[A-Za-z_\\][\w.\\?]*/;
const OPERAND_START = /[A-Za-z_$'(\\]/;

class UnsupportedFormula extends Error {}

const unsupported = (): never => {
  throw new UnsupportedFormula();
};

const isReference = (node: Node): boolean =>
  node.kind === 'reference' ||
  node.kind === 'name' ||
  node.kind === 'function' ||
  (node.kind === 'paren' && isReference(node.inner)) ||
  (node.kind === 'binary' && [' ', ',', ':'].includes(node.operator));

const parse = (formula: string, book: EncodingBook, inName: boolean): Node => {
  let at = 0;

  const skipSpaces = (): boolean => {
    const start = at;
    while (at < formula.length && /\s/.test(formula[at])) at++;
    return at > start;
  };
  const rest = () => formula.slice(at);
  const take = (pattern: RegExp): RegExpExecArray | null => {
    const match = pattern.exec(rest());
    if (match) at += match[0].length;
    return match;
  };
  const expect = (character: string) => {
    skipSpaces();
    if (formula[at] !== character) unsupported();
    at++;
  };

  const cell = (columnSign: string, letters: string, rowSign: string, digits: string): Cell => {
    const column = columnLetterToIndex(letters.toUpperCase());
    const row = Number(digits) - 1;
    if (column > LAST_COLUMN || row < 0 || row > LAST_ROW) unsupported();
    return { row, column, rowAbsolute: rowSign === '$', columnAbsolute: columnSign === '$' };
  };

  const reference = (sheets?: [number, number]): Node => {
    if (sheets && take(/^#REF!/i)) return { kind: 'reference', sheets };
    if (inName && !sheets) unsupported();
    let match = take(AREA);
    if (match) {
      return {
        kind: 'reference',
        sheets,
        first: cell(match[1], match[2], match[3], match[4]),
        last: cell(match[5], match[6], match[7], match[8]),
      };
    }
    match = take(COLUMNS);
    if (match) {
      const first = cell(match[1], match[2], '', '1');
      const last = cell(match[3], match[4], '', String(LAST_ROW + 1));
      return { kind: 'reference', sheets, first, last };
    }
    match = take(ROWS);
    if (match) {
      const first = cell('', 'A', match[1], match[2]);
      const last = cell('', 'IV', match[3], match[4]);
      return { kind: 'reference', sheets, first, last };
    }
    match = take(CELL);
    if (match) {
      return { kind: 'reference', sheets, first: cell(match[1], match[2], match[3], match[4]) };
    }
    return unsupported();
  };

  const sheetRange = (text: string): [number, number] => {
    const [first, last = first] = text.split(':');
    const firstIndex = book.sheetIndex(first) ?? unsupported();
    const lastIndex = book.sheetIndex(last) ?? unsupported();
    return firstIndex <= lastIndex ? [firstIndex, lastIndex] : [lastIndex, firstIndex];
  };

  const quotedSheet = (): [number, number] => {
    at++;
    let name = '';
    for (;;) {
      if (at >= formula.length) unsupported();
      if (formula[at] === "'") {
        if (formula[at + 1] !== "'") break;
        at++;
      }
      name += formula[at++];
    }
    at++;
    if (formula[at] !== '!') unsupported();
    at++;
    return sheetRange(name);
  };

  const stringLiteral = (): string => {
    at++;
    let text = '';
    for (;;) {
      if (at >= formula.length) unsupported();
      if (formula[at] === '"') {
        if (formula[at + 1] !== '"') break;
        at++;
      }
      text += formula[at++];
    }
    at++;
    return text;
  };

  const errorLiteral = (): number => {
    const upper = rest().toUpperCase();
    const found = errorLiteralList().find(([text]) => upper.startsWith(text)) ?? unsupported();
    at += found[0].length;
    return found[1];
  };

  const arrayItem = (): ArrayItem => {
    skipSpaces();
    const character = formula[at];
    if (character === '"') return stringLiteral();
    if (character === '#') return { error: errorLiteral() };
    const bool = take(BOOLEAN);
    if (bool) return bool[1].toUpperCase() === 'TRUE';
    const sign = character === '-' ? -1 : 1;
    if (character === '-' || character === '+') at++;
    const number = take(NUMBER) ?? unsupported();
    return sign * Number(number[0]);
  };

  const arrayConstant = (): Node => {
    at++;
    const rows: ArrayItem[][] = [[]];
    for (;;) {
      rows[rows.length - 1].push(arrayItem());
      skipSpaces();
      const separator = formula[at++];
      if (separator === '}') break;
      if (separator === ';') rows.push([]);
      else if (separator !== ',') unsupported();
    }
    if (rows.some(row => row.length !== rows[0].length)) unsupported();
    return { kind: 'array', rows };
  };

  const call = (name: string): Node => {
    const signature = functionSignature(name) ?? unsupported();
    const args: Node[] = [];
    skipSpaces();
    if (formula[at] === ')') at++;
    else {
      for (;;) {
        skipSpaces();
        args.push(formula[at] === ',' || formula[at] === ')' ? { kind: 'missing' } : binary(0));
        skipSpaces();
        const separator = formula[at++];
        if (separator === ')') break;
        if (separator !== ',') unsupported();
      }
    }
    if (args.length < signature.minimum || args.length > signature.maximum) unsupported();
    return { kind: 'function', signature, args };
  };

  const primary = (): Node => {
    skipSpaces();
    const character = formula[at];
    if (character === undefined) return unsupported();
    if (character === '(') {
      at++;
      let inner = binary(0);
      for (;;) {
        skipSpaces();
        if (formula[at] !== ',') break;
        at++;
        const right = binary(0);
        if (!isReference(inner) || !isReference(right)) unsupported();
        inner = { kind: 'binary', operator: ',', left: inner, right };
      }
      expect(')');
      return { kind: 'paren', inner };
    }
    if (character === '{') return arrayConstant();
    if (character === '"') return { kind: 'string', value: stringLiteral() };
    if (character === '#') return { kind: 'error', code: errorLiteral() };
    if (character === "'") return reference(quotedSheet());
    if (ROWS.test(rest()) || character === '$') return reference();
    const number = take(NUMBER);
    if (number) return { kind: 'number', value: Number(number[0]) };
    const sheet = take(SHEET);
    if (sheet) return reference(sheetRange(sheet[1]));
    const functionCall = take(FUNCTION);
    if (functionCall) return call(functionCall[1]);
    if (AREA.test(rest()) || COLUMNS.test(rest()) || CELL.test(rest())) return reference();
    const bool = take(BOOLEAN);
    if (bool) return { kind: 'boolean', value: bool[1].toUpperCase() === 'TRUE' };
    const name = take(NAME) ?? unsupported();
    return { kind: 'name', index: book.nameIndex(name[0]) ?? unsupported() };
  };

  const range = (): Node => {
    let node = primary();
    while (formula[at] === ':') {
      at++;
      const right = primary();
      if (!isReference(node) || !isReference(right)) unsupported();
      node = { kind: 'binary', operator: ':', left: node, right };
    }
    return node;
  };

  const intersection = (): Node => {
    let node = range();
    for (;;) {
      const start = at;
      if (!skipSpaces() || !OPERAND_START.test(formula[at] ?? '') || !isReference(node)) {
        at = start;
        return node;
      }
      const right = range();
      if (!isReference(right)) unsupported();
      node = { kind: 'binary', operator: ' ', left: node, right };
    }
  };

  const percent = (): Node => {
    let node = intersection();
    for (;;) {
      skipSpaces();
      if (formula[at] !== '%') return node;
      at++;
      node = { kind: 'percent', operand: node };
    }
  };

  const unary = (): Node => {
    skipSpaces();
    const character = formula[at];
    if (character === '-' || character === '+') {
      at++;
      return { kind: 'unary', operator: character, operand: unary() };
    }
    return percent();
  };

  const binary = (level: number): Node => {
    if (level >= OPERATOR_LEVELS.length) return unary();
    let node = binary(level + 1);
    for (;;) {
      skipSpaces();
      const operator = OPERATOR_LEVELS[level].find(symbol => formula.startsWith(symbol, at));
      if (!operator) return node;
      at += operator.length;
      node = { kind: 'binary', operator, left: node, right: binary(level + 1) };
    }
  };

  const root = binary(0);
  skipSpaces();
  if (at < formula.length) unsupported();
  return root;
};

class TokenWriter {
  private data: number[] = [];

  byte(value: number) {
    this.data.push(value & 0xff);
  }

  short(value: number) {
    this.byte(value);
    this.byte(value >>> 8);
  }

  double(value: number) {
    const view = new DataView(new ArrayBuffer(8));
    view.setFloat64(0, value, true);
    for (let index = 0; index < 8; index++) this.byte(view.getUint8(index));
  }

  text(value: string, lengthSize: 1 | 2) {
    if (lengthSize === 1) this.byte(value.length);
    else this.short(value.length);
    const wide = [...value].some(character => character.charCodeAt(0) > 0xff);
    this.byte(wide ? 1 : 0);
    for (let index = 0; index < value.length; index++) {
      if (wide) this.short(value.charCodeAt(index));
      else this.byte(value.charCodeAt(index));
    }
  }

  patchShort(offset: number, value: number) {
    this.data[offset] = value & 0xff;
    this.data[offset + 1] = (value >>> 8) & 0xff;
  }

  get length() {
    return this.data.length;
  }

  bytes(): Uint8Array {
    return Uint8Array.from(this.data);
  }
}

const CLASS_OFFSET: Record<OperandClass, number> = { R: 0x00, V: 0x20, A: 0x40 };
const IF_FUNCTION = 1;
const ATTRIBUTE = 0x19;
const ATTRIBUTE_IF = 0x02;
const ATTRIBUTE_SKIP = 0x08;
const ATTRIBUTE_SIZE = 4;
const FUNCTION_TOKEN_SIZE = 4;

const operandClass = (expected: OperandClass): OperandClass => (expected === 'A' ? 'A' : 'V');

const emit = (root: Node, book: EncodingBook, rootClass: OperandClass): EncodedFormula => {
  const tokens = new TokenWriter();
  const extra = new TokenWriter();
  let isVolatile = false;

  const location = ({ row, column, rowAbsolute, columnAbsolute }: Cell) => {
    tokens.short(row);
    tokens.short(column | (columnAbsolute ? 0 : 0x4000) | (rowAbsolute ? 0 : 0x8000));
  };

  const columnField = ({ column, rowAbsolute, columnAbsolute }: Cell) =>
    column | (columnAbsolute ? 0 : 0x4000) | (rowAbsolute ? 0 : 0x8000);

  const reference = (node: Extract<Node, { kind: 'reference' }>, expected: OperandClass) => {
    const offset = CLASS_OFFSET[expected];
    const ixti = node.sheets ? book.referenceIndex(...node.sheets) : undefined;
    const first = node.first;
    if (!first) {
      tokens.byte(0x3c + offset);
      tokens.short(ixti ?? 0);
      for (let index = 0; index < 4; index++) tokens.byte(0);
      return;
    }
    const last = node.last;
    if (!last) {
      tokens.byte((ixti === undefined ? 0x24 : 0x3a) + offset);
      if (ixti !== undefined) tokens.short(ixti);
      location(first);
      return;
    }
    tokens.byte((ixti === undefined ? 0x25 : 0x3b) + offset);
    if (ixti !== undefined) tokens.short(ixti);
    const [top, bottom] = first.row <= last.row ? [first, last] : [last, first];
    const [left, right] = first.column <= last.column ? [first, last] : [last, first];
    tokens.short(top.row);
    tokens.short(bottom.row);
    tokens.short(columnField({ ...left, rowAbsolute: top.rowAbsolute }));
    tokens.short(columnField({ ...right, rowAbsolute: bottom.rowAbsolute }));
  };

  const arrayConstant = (rows: ArrayItem[][], expected: OperandClass) => {
    tokens.byte(0x20 + CLASS_OFFSET[expected === 'V' ? 'V' : 'A']);
    for (let index = 0; index < 7; index++) tokens.byte(0);
    if (rows[0].length > LAST_COLUMN + 1 || rows.length > LAST_ROW + 1) unsupported();
    extra.byte(rows[0].length - 1);
    extra.short(rows.length - 1);
    for (const item of rows.flat()) {
      if (typeof item === 'number') {
        if (!Number.isFinite(item)) unsupported();
        extra.byte(0x01);
        extra.double(item);
      } else if (typeof item === 'string') {
        if (item.length > MAX_STRING_LENGTH) unsupported();
        extra.byte(0x02);
        extra.text(item, 2);
      } else {
        extra.byte(typeof item === 'boolean' ? 0x04 : 0x10);
        extra.byte(typeof item === 'boolean' ? Number(item) : item.error);
        for (let index = 0; index < 7; index++) extra.byte(0);
      }
    }
  };

  const visit = (node: Node, expected: OperandClass): void => {
    switch (node.kind) {
      case 'number':
        if (!Number.isFinite(node.value)) unsupported();
        if (Number.isInteger(node.value) && node.value >= 0 && node.value <= 0xffff) {
          tokens.byte(0x1e);
          tokens.short(node.value);
        } else {
          tokens.byte(0x1f);
          tokens.double(node.value);
        }
        return;
      case 'string':
        if (node.value.length > MAX_STRING_LENGTH) unsupported();
        tokens.byte(0x17);
        tokens.text(node.value, 1);
        return;
      case 'boolean':
        tokens.byte(0x1d);
        tokens.byte(node.value ? 1 : 0);
        return;
      case 'error':
        tokens.byte(0x1c);
        tokens.byte(node.code);
        return;
      case 'missing':
        tokens.byte(0x16);
        return;
      case 'array':
        arrayConstant(node.rows, expected);
        return;
      case 'reference':
        reference(node, expected);
        return;
      case 'name':
        tokens.byte(0x23 + CLASS_OFFSET[expected]);
        tokens.short(node.index);
        tokens.short(0);
        return;
      case 'function': {
        const { signature, args } = node;
        isVolatile ||= signature.volatile;
        const isIf = signature.index === IF_FUNCTION;
        const skips: number[] = [];
        args.forEach((arg, index) => {
          const declared =
            signature.parameters[Math.min(index, signature.parameters.length - 1)] ?? 'V';
          visit(arg, declared === 'V' && expected === 'A' ? 'A' : declared);
          if (!isIf) return;
          skips.push(tokens.length);
          tokens.byte(ATTRIBUTE);
          tokens.byte(index === 0 ? ATTRIBUTE_IF : ATTRIBUTE_SKIP);
          tokens.short(0);
        });
        if (isIf) {
          const [condition, ...branches] = skips;
          tokens.patchShort(condition + 2, branches[0] - condition);
          const end = tokens.length + FUNCTION_TOKEN_SIZE;
          for (const skip of branches) {
            tokens.patchShort(skip + 2, end - (skip + ATTRIBUTE_SIZE) - 1);
          }
        }
        const tokenClass =
          expected === 'A' || signature.returns === 'A'
            ? 'A'
            : expected === 'R' && signature.returns === 'R'
              ? 'R'
              : 'V';
        if (signature.minimum === signature.maximum) {
          tokens.byte(0x21 + CLASS_OFFSET[tokenClass]);
        } else {
          tokens.byte(0x22 + CLASS_OFFSET[tokenClass]);
          tokens.byte(args.length);
        }
        tokens.short(signature.index);
        return;
      }
      case 'unary':
        visit(node.operand, operandClass(expected));
        tokens.byte(node.operator === '+' ? 0x12 : 0x13);
        return;
      case 'percent':
        visit(node.operand, operandClass(expected));
        tokens.byte(0x14);
        return;
      case 'binary': {
        const isReferenceOperator = [' ', ',', ':'].includes(node.operator);
        const operands = isReferenceOperator ? 'R' : operandClass(expected);
        visit(node.left, operands);
        visit(node.right, operands);
        tokens.byte(BINARY_CODES[node.operator]);
        return;
      }
      case 'paren':
        visit(node.inner, expected);
        tokens.byte(0x15);
    }
  };

  visit(root, rootClass);
  if (tokens.length + 4 > MAX_FORMULA_BYTES) unsupported();
  const body = tokens.bytes();
  if (!isVolatile) return { tokens: body, extra: extra.bytes() };
  const withAttribute = new Uint8Array(body.length + 4);
  withAttribute.set([0x19, 0x01, 0x00, 0x00]);
  withAttribute.set(body, 4);
  return { tokens: withAttribute, extra: extra.bytes() };
};

export const encodeFormula = (
  formula: string,
  book: EncodingBook,
  inName = false
): EncodedFormula | undefined => {
  try {
    return emit(parse(formula.replace(/^=/, ''), book, inName), book, inName ? 'R' : 'V');
  } catch (error) {
    if (error instanceof UnsupportedFormula || error instanceof RangeError) return undefined;
    throw error;
  }
};
