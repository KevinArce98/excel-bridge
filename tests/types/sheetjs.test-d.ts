import { describe, expectTypeOf, it } from 'vitest';
import * as XLSX from '../../src/sheetjs';
import XLSXDefault from '../../src/sheetjs';
import { formatCellValue, sheetToHtml } from '../../src';
import type { CellObject, Range, WorkBook, WorkSheet } from '../../src/sheetjs';
import type { ParsedSheet } from '../../src';

declare const bytes: Uint8Array;
declare const table: HTMLTableElement;
declare const sheet: ParsedSheet;

describe('SheetJS code compiles unchanged against excel-bridge/sheetjs', () => {
  it('reads cells and rows the SheetJS way', () => {
    const workbook: WorkBook = XLSX.read(bytes, { type: 'array', cellDates: true });
    const worksheet: WorkSheet = workbook.Sheets[workbook.SheetNames[0]];
    const value = worksheet['A1'].v;
    const cell: CellObject | undefined = worksheet[XLSX.utils.encode_cell({ r: 0, c: 0 })];
    const range: Range = XLSX.utils.decode_range(worksheet['!ref'] ?? 'A1');
    const rows = XLSX.utils.sheet_to_json<{ name: string; qty: number }>(worksheet);
    const loose = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

    expectTypeOf(value).toBeAny();
    expectTypeOf(cell).toEqualTypeOf<CellObject | undefined>();
    expectTypeOf(range.s.r).toBeNumber();
    expectTypeOf(rows).toEqualTypeOf<{ name: string; qty: number }[]>();
    expectTypeOf(loose).items.toBeAny();
  });

  it('builds and writes workbooks', () => {
    const worksheet = XLSX.utils.aoa_to_sheet([
      ['a', 1],
      [new Date(), true],
    ]);
    worksheet['!cols'] = [{ wch: 20 }];
    worksheet['!merges'] = [XLSX.utils.decode_range('A1:B1')];
    XLSX.utils.sheet_add_json(worksheet, [{ a: 1 }], { origin: -1, skipHeader: true });
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Data');
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.table_to_sheet(table), 'Table');

    expectTypeOf(
      XLSX.write(workbook, { type: 'array', bookType: 'xlsx' })
    ).toEqualTypeOf<ArrayBuffer>();
    expectTypeOf(
      XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' })
    ).toEqualTypeOf<Uint8Array>();
    expectTypeOf(XLSX.write(workbook, { type: 'base64' })).toBeString();
    expectTypeOf(XLSX.writeFile).parameters.toEqualTypeOf<
      [WorkBook, string, XLSX.WritingOptions?]
    >();
    expectTypeOf(XLSXDefault.utils).toEqualTypeOf(XLSX.utils);
    expectTypeOf(XLSX.SSF.format('0.00', 1)).toBeString();
  });

  it('accepts the book types the layer can write', () => {
    expectTypeOf<'ods'>().not.toMatchTypeOf<XLSX.BookType>();
    expectTypeOf<'xls'>().toMatchTypeOf<XLSX.BookType>();
    expectTypeOf<'biff8'>().toMatchTypeOf<XLSX.BookType>();
    expectTypeOf<'csv'>().toMatchTypeOf<XLSX.BookType>();
  });
});

describe('root helpers', () => {
  it('formats values and renders sheets', () => {
    expectTypeOf(formatCellValue(1, '0.00')).toBeString();
    expectTypeOf(formatCellValue(new Date(), 14, { date1904: true })).toBeString();
    expectTypeOf(sheetToHtml(sheet, { id: 'x', editable: true })).toBeString();
  });
});
