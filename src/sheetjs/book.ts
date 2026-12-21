import { invalidInput } from '../core/errors';
import { validateSheetName } from '../core/sheet-name';
import { tableToSheet } from '../html/table';
import type { HtmlTableLike } from '../html/table';
import {
  decode_range,
  encode_cell,
  encode_col,
  encode_range,
  encode_row,
  safe_decode_range,
} from './address';
import { sheet_add_aoa } from './build';
import { typedTableCell } from './csv';
import type {
  CellAddress,
  CellObject,
  NumberFormat,
  Range,
  Table2BookOpts,
  Table2SheetOpts,
  WorkBook,
  WorkSheet,
} from './types';

const MAX_SHEETS = 0xffff;
const MAX_SHEET_NAME_LENGTH = 31;

export const book_new = (worksheet?: WorkSheet, name?: string): WorkBook => {
  const workbook: WorkBook = { SheetNames: [], Sheets: {} };
  if (worksheet) book_append_sheet(workbook, worksheet, name || 'Sheet1');
  return workbook;
};

export function book_append_sheet(
  workbook: WorkBook,
  worksheet: WorkSheet,
  name?: string,
  roll?: boolean
): string {
  let sheetName = name;
  if (!sheetName) {
    for (let index = 1; index <= MAX_SHEETS; index++) {
      if (!workbook.SheetNames.includes(`Sheet${index}`)) {
        sheetName = `Sheet${index}`;
        break;
      }
    }
  }
  if (!sheetName || workbook.SheetNames.length >= MAX_SHEETS)
    throw invalidInput('Too many worksheets');
  if (
    roll &&
    workbook.SheetNames.includes(sheetName) &&
    sheetName.length < MAX_SHEET_NAME_LENGTH + 1
  ) {
    const digits = /\d+$/.exec(sheetName);
    const root = digits ? sheetName.slice(0, digits.index) : sheetName;
    for (let index = (digits ? Number(digits[0]) : 0) + 1; index <= MAX_SHEETS; index++) {
      if (!workbook.SheetNames.includes(root + index)) {
        sheetName = root + index;
        break;
      }
    }
  }
  validateSheetName(sheetName);
  if (workbook.SheetNames.includes(sheetName)) {
    throw invalidInput(`Worksheet with name |${sheetName}| already exists!`);
  }
  workbook.SheetNames.push(sheetName);
  workbook.Sheets[sheetName] = worksheet;
  return sheetName;
}

const sheetIndex = (workbook: WorkBook, sheet: number | string): number => {
  const index = typeof sheet === 'number' ? sheet : workbook.SheetNames.indexOf(sheet);
  if (!Number.isInteger(index) || index < 0 || index >= workbook.SheetNames.length) {
    throw invalidInput(
      `Cannot find sheet ${typeof sheet === 'number' ? `# ${sheet}` : `name |${sheet}|`}`
    );
  }
  return index;
};

export function book_set_sheet_visibility(
  workbook: WorkBook,
  sheet: number | string,
  visibility: number
): void {
  const index = sheetIndex(workbook, sheet);
  if (visibility !== 0 && visibility !== 1 && visibility !== 2) {
    throw invalidInput(`Bad sheet visibility setting ${visibility}`);
  }
  const book = (workbook.Workbook ??= {});
  const sheets = (book.Sheets ??= []);
  sheets[index] = { ...sheets[index], Hidden: visibility };
}

export const sheet_new = (): WorkSheet => ({});

export function sheet_get_cell(
  worksheet: WorkSheet,
  address: string | CellAddress | number,
  column?: number
): CellObject {
  const key =
    typeof address === 'string'
      ? address
      : typeof address === 'number'
        ? encode_col(column ?? 0) + encode_row(address)
        : encode_cell(address);
  const existing = worksheet[key] as CellObject | undefined;
  if (existing) return existing;
  const stub: CellObject = { t: 'z' };
  worksheet[key] = stub;
  return stub;
}

export const cell_set_number_format = (cell: CellObject, format: NumberFormat): CellObject => {
  cell.z = format;
  return cell;
};

export const cell_set_hyperlink = (
  cell: CellObject,
  target?: string,
  tooltip?: string
): CellObject => {
  if (!target) delete cell.l;
  else cell.l = tooltip ? { Target: target, Tooltip: tooltip } : { Target: target };
  return cell;
};

export const cell_set_internal_link = (
  cell: CellObject,
  range: string,
  tooltip?: string
): CellObject => cell_set_hyperlink(cell, `#${range}`, tooltip);

export const cell_add_comment = (cell: CellObject, text: string, author?: string): void => {
  (cell.c ??= []).push({ t: text, a: author || 'SheetJS' });
};

export function sheet_set_array_formula(
  worksheet: WorkSheet,
  range: Range | string,
  formula: string,
  dynamic?: boolean
): WorkSheet {
  const decoded = typeof range === 'string' ? safe_decode_range(range) : range;
  const text = typeof range === 'string' ? range : encode_range(range);
  for (let row = decoded.s.r; row <= decoded.e.r; row++) {
    for (let column = decoded.s.c; column <= decoded.e.c; column++) {
      const cell = sheet_get_cell(worksheet, row, column);
      cell.t = 'n';
      cell.F = text;
      delete cell.v;
      if (row === decoded.s.r && column === decoded.s.c) {
        cell.f = formula;
        if (dynamic) cell.D = true;
      }
    }
  }
  const current = worksheet['!ref'] ? decode_range(worksheet['!ref']) : { ...decoded };
  worksheet['!ref'] = encode_range({
    s: { r: Math.min(current.s.r, decoded.s.r), c: Math.min(current.s.c, decoded.s.c) },
    e: { r: Math.max(current.e.r, decoded.e.r), c: Math.max(current.e.c, decoded.e.c) },
  });
  return worksheet;
}

export function table_to_sheet(table: HtmlTableLike, options: Table2SheetOpts = {}): WorkSheet {
  const { data, mergeCells } = tableToSheet(table, {
    raw: true,
    skipHidden: options.display === true,
  });
  const rows = data.map(row =>
    row.map(value => typedTableCell(value === null ? '' : String(value), options))
  );
  const worksheet = sheet_add_aoa({}, rows);
  if (rows.length === 0) worksheet['!ref'] = 'A1';
  if (mergeCells?.length) worksheet['!merges'] = mergeCells.map(decode_range);
  return worksheet;
}

export const table_to_book = (table: HtmlTableLike, options: Table2BookOpts = {}): WorkBook =>
  book_new(table_to_sheet(table, options), options.sheet || 'Sheet1');
