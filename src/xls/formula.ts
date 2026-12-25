import { indexToColumnLetter } from '../core/cell-ref';
import { readUint16 } from '../core/bytes';
import { ERROR_CODES } from './error-codes';
import { USER_DEFINED_FUNCTION, fixedArgumentCount, functionNames } from './functions';

export type BookKind = 'self' | 'addIn' | 'external';

export interface ReferencedBook {
  kind: BookKind;
  number: number;
  sheetNames: string[];
  names: string[];
}

export interface FormulaBook {
  sheetNames: string[];
  definedNames: Array<string | undefined>;
  books: ReferencedBook[];
  references: Array<[book: number, firstSheet: number, lastSheet: number]>;
}

const LAST_ROW = 0xffff;
const LAST_COLUMN = 0xff;
const DELETED_SHEET = 0xffff;
const WORKBOOK_SCOPE = 0xfffe;
const COLUMN_MASK = 0x3fff;
const COLUMN_RELATIVE = 0x4000;
const ROW_RELATIVE = 0x8000;
const COMMAND_EQUIVALENT = 0x8000;

const BINARY_OPERATORS = [
  '+',
  '-',
  '*',
  '/',
  '^',
  '&',
  '<',
  '<=',
  '=',
  '>=',
  '>',
  '<>',
  ' ',
  ',',
  ':',
];

const PLAIN_SHEET_NAME = /^[A-Za-z_][A-Za-z0-9_.]*$/;
const REFERENCE_LIKE_NAME = /^(?:[A-Za-z]{1,3}\d+|[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*)$/;

const formulaSheetName = (name: string): string =>
  PLAIN_SHEET_NAME.test(name) && !REFERENCE_LIKE_NAME.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;

class UndecodableFormula extends Error {}

const fail = (): never => {
  throw new UndecodableFormula();
};

const formulaNumber = (value: number): string =>
  Number.isFinite(value) ? String(value).replace('e', 'E') : fail();

const quoted = (text: string): string => `"${text.replace(/"/g, '""')}"`;

const errorText = (code: number): string => ERROR_CODES[code] ?? fail();

interface Location {
  row: number;
  column: number;
  rowRelative: boolean;
  columnRelative: boolean;
}

const cellText = ({ row, column, rowRelative, columnRelative }: Location): string =>
  `${columnRelative ? '' : '$'}${indexToColumnLetter(column)}${rowRelative ? '' : '$'}${row + 1}`;

const areaText = (first: Location, last: Location): string => {
  if (first.row === 0 && last.row === LAST_ROW) {
    return `${first.columnRelative ? '' : '$'}${indexToColumnLetter(first.column)}:${
      last.columnRelative ? '' : '$'
    }${indexToColumnLetter(last.column)}`;
  }
  if (first.column === 0 && last.column === LAST_COLUMN) {
    return `${first.rowRelative ? '' : '$'}${first.row + 1}:${last.rowRelative ? '' : '$'}${last.row + 1}`;
  }
  return `${cellText(first)}:${cellText(last)}`;
};

export const decodeFormula = (
  bytes: Uint8Array,
  start: number,
  size: number,
  extraEnd: number,
  row: number,
  column: number,
  book: FormulaBook
): string | undefined => {
  const end = start + size;
  if (size <= 0 || end > extraEnd) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let at = start;
  let extra = end;
  const stack: string[] = [];
  let spaces = '';
  let spacesBeforeOpen = '';
  let spacesBeforeClose = '';

  const need = (count: number): number => (at + count <= end ? at : fail());
  const needExtra = (count: number): number => (extra + count <= extraEnd ? extra : fail());
  const pop = (): string => stack.pop() ?? fail();
  const push = (text: string) => {
    stack.push(spaces + text);
    spaces = '';
  };
  const takeSpaces = (): string => {
    const taken = spaces;
    spaces = '';
    return taken;
  };
  const enclose = (text: string): string => {
    const enclosed = `${spacesBeforeOpen}(${text}${spacesBeforeClose})`;
    spacesBeforeOpen = '';
    spacesBeforeClose = '';
    return enclosed;
  };

  const readText = (offset: number, count: number, wide: boolean, limit: number): string => {
    const width = wide ? 2 : 1;
    if (offset + count * width > limit) fail();
    let text = '';
    for (let index = 0; index < count; index++) {
      text += String.fromCharCode(
        wide ? readUint16(bytes, offset + index * 2) : bytes[offset + index]
      );
    }
    return text;
  };

  const location = (rowField: number, columnField: number, relativeToCell: boolean): Location => {
    const rowRelative = (columnField & ROW_RELATIVE) !== 0;
    const columnRelative = (columnField & COLUMN_RELATIVE) !== 0;
    const columnIndex = columnField & COLUMN_MASK;
    if (relativeToCell) {
      return {
        row: rowRelative ? (row + rowField) & LAST_ROW : rowField,
        column: columnRelative
          ? (column + columnIndex) & LAST_COLUMN
          : columnIndex > LAST_COLUMN
            ? fail()
            : columnIndex,
        rowRelative,
        columnRelative,
      };
    }
    return {
      row: rowField,
      column: columnIndex > LAST_COLUMN ? fail() : columnIndex,
      rowRelative,
      columnRelative,
    };
  };

  const cellAt = (offset: number, relativeToCell: boolean): string =>
    cellText(location(readUint16(bytes, offset), readUint16(bytes, offset + 2), relativeToCell));

  const areaAt = (offset: number, relativeToCell: boolean): string =>
    areaText(
      location(readUint16(bytes, offset), readUint16(bytes, offset + 4), relativeToCell),
      location(readUint16(bytes, offset + 2), readUint16(bytes, offset + 6), relativeToCell)
    );

  const sheetPrefix = (ixti: number): string => {
    const [bookIndex, first, last] = book.references[ixti] ?? fail();
    const referenced = book.books[bookIndex] ?? fail();
    if (first === DELETED_SHEET || last === DELETED_SHEET) return '#REF!';
    if (first === WORKBOOK_SCOPE) return '';
    const names = referenced.kind === 'self' ? book.sheetNames : referenced.sheetNames;
    const firstName = names[first] ?? fail();
    const lastName = names[last] ?? fail();
    const sheets = first === last ? firstName : `${firstName}:${lastName}`;
    const isPlain = [firstName, lastName].every(name => formulaSheetName(name) === name);
    const qualified = referenced.kind === 'external' ? `[${referenced.number}]${sheets}` : sheets;
    return `${isPlain ? qualified : `'${qualified.replace(/'/g, "''")}'`}!`;
  };

  const reference3d = (offset: number, text: (from: number) => string): string => {
    const prefix = sheetPrefix(readUint16(bytes, offset));
    return prefix === '#REF!' ? '#REF!' : `${prefix}${text(offset + 2)}`;
  };

  const externalName = (ixti: number, index: number): string => {
    const [bookIndex] = book.references[ixti] ?? fail();
    const referenced = book.books[bookIndex] ?? fail();
    if (referenced.kind === 'self') return book.definedNames[index - 1] ?? fail();
    const name = referenced.names[index - 1] ?? fail();
    return referenced.kind === 'external' ? `[${referenced.number}]!${name}` : name;
  };

  const arrayConstant = (): string => {
    const columns = bytes[needExtra(3)] + 1;
    const rows = readUint16(bytes, extra + 1) + 1;
    extra += 3;
    const lines: string[] = [];
    for (let line = 0; line < rows; line++) {
      const values: string[] = [];
      for (let item = 0; item < columns; item++) {
        const kind = bytes[needExtra(1)];
        extra += 1;
        if (kind === 0x02) {
          const count = readUint16(bytes, needExtra(3));
          const wide = (bytes[extra + 2] & 1) === 1;
          values.push(quoted(readText(extra + 3, count, wide, extraEnd)));
          extra += 3 + count * (wide ? 2 : 1);
          continue;
        }
        const value = needExtra(8);
        extra += 8;
        if (kind === 0x00) values.push('');
        else if (kind === 0x01) {
          values.push(formulaNumber(view.getFloat64(value, true)));
        } else if (kind === 0x04) values.push(bytes[value] ? 'TRUE' : 'FALSE');
        else if (kind === 0x10) values.push(errorText(bytes[value]));
        else fail();
      }
      lines.push(values.join(','));
    }
    return `{${lines.join(';')}}`;
  };

  const call = (name: string, count: number) => {
    if (stack.length < count) fail();
    const args = stack.splice(stack.length - count, count);
    push(`${name}${enclose(args.join(','))}`);
  };

  const applyAttribute = () => {
    need(4);
    const kind = bytes[at + 1];
    const data = readUint16(bytes, at + 2);
    at += 4;
    if (kind & 0x04) {
      need((data + 1) * 2);
      at += (data + 1) * 2;
    } else if (kind & 0x10) {
      push(`SUM${enclose(pop())}`);
    } else if (kind & 0x40) {
      const type = data & 0xff;
      const text = (type & 1 ? '\n' : ' ').repeat(data >> 8);
      if (type === 2 || type === 3) spacesBeforeOpen += text;
      else if (type === 4 || type === 5) spacesBeforeClose += text;
      else spaces += text;
    }
  };

  try {
    while (at < end) {
      const type = bytes[at];
      if (type >= 0x03 && type <= 0x11) {
        at += 1;
        const right = pop();
        const left = pop();
        stack.push(`${left}${takeSpaces()}${BINARY_OPERATORS[type - 3]}${right}`);
        continue;
      }
      switch (type) {
        case 0x12:
        case 0x13:
          at += 1;
          stack.push(`${takeSpaces()}${type === 0x12 ? '+' : '-'}${pop()}`);
          continue;
        case 0x14:
          at += 1;
          stack.push(`${pop()}${takeSpaces()}%`);
          continue;
        case 0x15:
          at += 1;
          push(enclose(pop()));
          continue;
        case 0x16:
          at += 1;
          push('');
          continue;
        case 0x17: {
          const count = bytes[need(3) + 1];
          const wide = (bytes[at + 2] & 1) === 1;
          push(quoted(readText(at + 3, count, wide, end)));
          at += 3 + count * (wide ? 2 : 1);
          continue;
        }
        case 0x19:
          applyAttribute();
          continue;
        case 0x1c:
          push(errorText(bytes[need(2) + 1]));
          at += 2;
          continue;
        case 0x1d:
          push(bytes[need(2) + 1] ? 'TRUE' : 'FALSE');
          at += 2;
          continue;
        case 0x1e:
          push(String(readUint16(bytes, need(3) + 1)));
          at += 3;
          continue;
        case 0x1f:
          push(formulaNumber(view.getFloat64(need(9) + 1, true)));
          at += 9;
          continue;
      }
      if (type < 0x20 || type > 0x7f) fail();
      const token = 0x20 | (type & 0x1f);
      const body = at + 1;
      switch (token) {
        case 0x20:
          need(8);
          at += 8;
          push(arrayConstant());
          break;
        case 0x21: {
          const index = readUint16(bytes, need(3) + 1);
          at += 3;
          call(functionNames()[index] || fail(), fixedArgumentCount(index) ?? fail());
          break;
        }
        case 0x22: {
          const count = bytes[need(4) + 1] & 0x7f;
          const index = readUint16(bytes, at + 2);
          at += 4;
          if (index & COMMAND_EQUIVALENT) fail();
          if (index === USER_DEFINED_FUNCTION) {
            if (count < 1 || stack.length < count) fail();
            const args = stack.splice(stack.length - count + 1, count - 1);
            push(`${pop()}${enclose(args.join(','))}`);
          } else {
            call(functionNames()[index] || fail(), count);
          }
          break;
        }
        case 0x23:
          need(5);
          at += 5;
          push(book.definedNames[readUint16(bytes, body) - 1] ?? fail());
          break;
        case 0x24:
        case 0x2c:
          need(5);
          at += 5;
          push(cellAt(body, token === 0x2c));
          break;
        case 0x25:
        case 0x2d:
          need(9);
          at += 9;
          push(areaAt(body, token === 0x2d));
          break;
        case 0x26:
          need(7);
          at += 7;
          extra += 2 + readUint16(bytes, needExtra(2)) * 8;
          needExtra(0);
          break;
        case 0x27:
        case 0x28:
          need(7);
          at += 7;
          break;
        case 0x29:
        case 0x2e:
        case 0x2f:
          need(3);
          at += 3;
          break;
        case 0x2a:
          need(5);
          at += 5;
          push('#REF!');
          break;
        case 0x2b:
          need(9);
          at += 9;
          push('#REF!');
          break;
        case 0x39:
          need(7);
          at += 7;
          push(externalName(readUint16(bytes, body), readUint16(bytes, body + 2)));
          break;
        case 0x3a:
          need(7);
          at += 7;
          push(reference3d(body, offset => cellAt(offset, false)));
          break;
        case 0x3b:
          need(11);
          at += 11;
          push(reference3d(body, offset => areaAt(offset, false)));
          break;
        case 0x3c:
        case 0x3d:
          need(token === 0x3c ? 7 : 11);
          at += token === 0x3c ? 7 : 11;
          push(reference3d(body, () => '#REF!'));
          break;
        default:
          fail();
      }
    }
    return stack.length === 1 ? stack[0] : undefined;
  } catch (error) {
    if (error instanceof UndecodableFormula || error instanceof RangeError) return undefined;
    throw error;
  }
};
