import { describe, expectTypeOf, it } from 'vitest';
import { csvToRows, readSheetWithSchema, sheetToCsv, tableToSheet } from '../../src';
import type {
  CellValue,
  ExcelData,
  ParsedSheet,
  SchemaRowError,
  StandardSchemaV1,
} from '../../src';

declare const sheet: ParsedSheet;
declare const cents: StandardSchemaV1<unknown, bigint>;
declare const table: HTMLTableElement;

describe('readSheetWithSchema', () => {
  it('infers required, optional, oneOf and Standard Schema output types', () => {
    const { rows, errors } = readSheetWithSchema(sheet, {
      name: { column: 'Name', type: 'string', required: true },
      age: { column: 'Age', type: 'integer' },
      joined: { column: 'Joined', type: 'date', required: true },
      active: { column: 'Active', type: 'boolean' },
      role: { column: 'Role', type: 'string', oneOf: ['admin', 'user'], required: true },
      price: { column: 'Price', type: 'number', validate: cents },
    });
    expectTypeOf(rows).toEqualTypeOf<
      {
        name: string;
        joined: Date;
        role: 'admin' | 'user';
        age?: number;
        active?: boolean;
        price?: bigint;
      }[]
    >();
    expectTypeOf(errors).toEqualTypeOf<SchemaRowError[]>();
  });

  it('types the value a validate function receives from the column type', () => {
    readSheetWithSchema(sheet, {
      when: {
        column: 'When',
        type: 'date',
        validate: value => {
          expectTypeOf(value).toEqualTypeOf<Date>();
          return undefined;
        },
      },
    });
  });

  it('returns the row schema output when one is given', () => {
    const rowSchema = {} as StandardSchemaV1<unknown, { id: string }>;
    const { rows } = readSheetWithSchema(
      sheet,
      { id: { column: 'Id', type: 'string' } },
      { rowSchema }
    );
    expectTypeOf(rows).toEqualTypeOf<{ id: string }[]>();
  });

  it('rejects an unknown column type', () => {
    // @ts-expect-error 'money' is not a column type
    readSheetWithSchema(sheet, { a: { column: 'A', type: 'money' } });
  });
});

describe('tables and CSV', () => {
  it('takes a real HTMLTableElement and returns writer input', () => {
    expectTypeOf(tableToSheet(table)).toEqualTypeOf<ExcelData>();
  });

  it('writes a parsed sheet to text and reads text back to cell values', () => {
    expectTypeOf(sheetToCsv(sheet)).toEqualTypeOf<string>();
    expectTypeOf(csvToRows('a,b')).toEqualTypeOf<CellValue[][]>();
  });
});
