import { describe, expect, it } from 'vitest';
import { ExcelReader, ExcelWriter, isExcelBridgeError, readSheetWithSchema } from '../src';
import type { CellValue, ParsedSheet, StandardSchemaResult, StandardSchemaV1 } from '../src';

const sheetOf = (data: CellValue[][]): ParsedSheet =>
  new ExcelReader().parseFromBuffer(new ExcelWriter().createWorkbookBuffer([{ data }])).sheets[0];

const fakeSchema = <Output>(
  check: (value: unknown) => StandardSchemaResult<Output>
): StandardSchemaV1<unknown, Output> => ({
  '~standard': { version: 1, vendor: 'fake', validate: check },
});

const positive = fakeSchema<number>(value =>
  typeof value === 'number' && value > 0 ? { value } : { issues: [{ message: 'must be positive' }] }
);

const people = sheetOf([
  ['Name', 'Age', 'Active', 'Joined', 'Role'],
  ['Ana', 34, true, new Date(2024, 0, 15), 'admin'],
  ['Ben', 'forty', 'yes', '2024-02-30', 'guest'],
  ['', 28, 'false', '2024-03-01', 'user'],
  [null, null, null, null, null],
  ['Cleo', '41', 1, 45000, 'user'],
]);

const peopleSchema = {
  name: { column: 'Name', type: 'string', required: true },
  age: { column: 'Age', type: 'integer', required: true },
  active: { column: 'Active', type: 'boolean' },
  joined: { column: 'Joined', type: 'date' },
  role: { column: 'Role', type: 'string', oneOf: ['admin', 'user'] },
} as const;

describe('readSheetWithSchema', () => {
  it('returns typed rows and one error per failing cell, with 1-based sheet rows', () => {
    const { rows, errors } = readSheetWithSchema(people, peopleSchema);

    expect(rows).toEqual([
      { name: 'Ana', age: 34, active: true, joined: new Date(2024, 0, 15), role: 'admin' },
      { name: 'Cleo', age: 41, active: true, joined: new Date(2023, 2, 15), role: 'user' },
    ]);
    expect(errors.map(({ row, column, reason }) => [row, column, reason])).toEqual([
      [3, 'Age', 'type'],
      [3, 'Active', 'type'],
      [3, 'Joined', 'type'],
      [3, 'Role', 'oneOf'],
      [4, 'Name', 'required'],
    ]);
    expect(errors[0]).toEqual({
      row: 3,
      column: 'Age',
      value: 'forty',
      reason: 'type',
      message: 'Row 3, column "Age": expected a whole number, got "forty"',
    });
    expect(errors[3].message).toBe('Row 3, column "Role": "guest" is not one of "admin", "user"');
  });

  it('omits optional fields whose cell is empty', () => {
    const { rows } = readSheetWithSchema(
      sheetOf([
        ['Name', 'Note'],
        ['Ana', '  '],
      ]),
      { name: { column: 'Name', type: 'string' }, note: { column: 'Note', type: 'string' } }
    );
    expect(rows).toEqual([{ name: 'Ana' }]);
  });

  it('reports each missing header once and returns no rows when a required one is missing', () => {
    const sheet = sheetOf([['Name'], ['Ana']]);
    const { rows, errors } = readSheetWithSchema(sheet, {
      name: { column: 'Name', type: 'string', required: true },
      age: { column: 'Age', type: 'number', required: true },
      city: { column: 'City', type: 'string' },
    });
    expect(rows).toEqual([]);
    expect(errors).toEqual([
      {
        row: 1,
        column: 'Age',
        value: undefined,
        reason: 'missingColumn',
        message: 'Row 1, column "Age": not found in the header row',
      },
      expect.objectContaining({ column: 'City', reason: 'missingColumn' }),
    ]);
  });

  it('keeps reading rows when only optional columns are missing', () => {
    const { rows, errors } = readSheetWithSchema(sheetOf([['Name'], ['Ana']]), {
      name: { column: 'Name', type: 'string', required: true },
      city: { column: 'City', type: 'string' },
    });
    expect(rows).toEqual([{ name: 'Ana' }]);
    expect(errors).toHaveLength(1);
  });

  it('reads the header from headerRow and counts rows from the sheet', () => {
    const sheet = sheetOf([['Report'], ['Qty'], [5], ['x']]);
    const { rows, errors } = readSheetWithSchema(
      sheet,
      { qty: { column: 'Qty', type: 'number' } },
      { headerRow: 1 }
    );
    expect(rows).toEqual([{ qty: 5 }]);
    expect(errors).toEqual([expect.objectContaining({ row: 4, reason: 'type' })]);
  });

  it('runs parse before the type check and reports what parse throws as invalid', () => {
    const sheet = sheetOf([['Price'], ['$1,200'], ['n/a'], ['oops']]);
    const { rows, errors } = readSheetWithSchema(sheet, {
      price: {
        column: 'Price',
        type: 'number',
        parse: value => {
          if (value === 'oops') throw new Error('cannot read a price');
          return value === 'n/a' ? null : String(value).replace(/[$,]/g, '');
        },
      },
    });
    expect(rows).toEqual([{ price: 1200 }, {}]);
    expect(errors).toEqual([expect.objectContaining({ row: 4, reason: 'invalid', value: 'oops' })]);
    expect(errors[0].message).toContain('cannot read a price');
  });

  it('reports the message a validate function returns', () => {
    const sheet = sheetOf([['Email'], ['a@b.c'], ['nope']]);
    const { rows, errors } = readSheetWithSchema(sheet, {
      email: {
        column: 'Email',
        type: 'string',
        validate: value => (value.includes('@') ? undefined : 'must contain @'),
      },
    });
    expect(rows).toEqual([{ email: 'a@b.c' }]);
    expect(errors[0]).toMatchObject({ row: 3, reason: 'invalid', value: 'nope' });
    expect(errors[0].message).toBe('Row 3, column "Email": must contain @');
  });

  it('treats error cells as type errors', () => {
    const { errors } = readSheetWithSchema(sheetOf([['Total'], [{ error: '#DIV/0!' }]]), {
      total: { column: 'Total', type: 'number' },
    });
    expect(errors[0]).toMatchObject({ reason: 'type', value: { error: '#DIV/0!' } });
    expect(errors[0].message).toContain('#DIV/0!');
  });

  it('accepts a Standard Schema as a column validator and keeps its output', () => {
    const doubled = fakeSchema<number>(value => ({ value: (value as number) * 2 }));
    const sheet = sheetOf([
      ['Qty', 'Size'],
      [3, 2],
      [-1, 4],
    ]);
    const { rows, errors } = readSheetWithSchema(sheet, {
      qty: { column: 'Qty', type: 'number', validate: positive },
      size: { column: 'Size', type: 'number', validate: doubled },
    });
    expect(rows).toEqual([{ qty: 3, size: 4 }]);
    expect(errors).toEqual([
      expect.objectContaining({ row: 3, column: 'Qty', reason: 'invalid', value: -1 }),
    ]);
    expect(errors[0].message).toBe('Row 3, column "Qty": must be positive');
  });

  it('runs a whole-row Standard Schema and maps issue paths to columns', () => {
    const range = fakeSchema<{ from: number; to: number; span: number }>(value => {
      const { from, to } = value as { from: number; to: number };
      if (from > to) {
        return { issues: [{ message: 'must not be after To', path: [{ key: 'from' }] }] };
      }
      if (to - from > 10) return { issues: [{ message: 'range too wide' }] };
      return { value: { from, to, span: to - from } };
    });
    const sheet = sheetOf([
      ['From', 'To'],
      [1, 3],
      [5, 2],
      [0, 50],
    ]);
    const { rows, errors } = readSheetWithSchema(
      sheet,
      {
        from: { column: 'From', type: 'number', required: true },
        to: { column: 'To', type: 'number', required: true },
      },
      { rowSchema: range }
    );
    expect(rows).toEqual([{ from: 1, to: 3, span: 2 }]);
    expect(errors).toEqual([
      expect.objectContaining({ row: 3, column: 'From', value: 5, reason: 'invalid' }),
      expect.objectContaining({ row: 4, column: '', value: { from: 0, to: 50 } }),
    ]);
  });

  it('skips the row schema for rows that already failed a column', () => {
    let calls = 0;
    const counting = fakeSchema(value => {
      calls++;
      return { value };
    });
    readSheetWithSchema(
      sheetOf([['N'], ['x'], [1]]),
      { n: { column: 'N', type: 'number' } },
      { rowSchema: counting }
    );
    expect(calls).toBe(1);
  });

  it('throws UNSUPPORTED for a schema that validates asynchronously', () => {
    const later: StandardSchemaV1 = {
      '~standard': { version: 1, vendor: 'async', validate: async value => ({ value }) },
    };
    try {
      readSheetWithSchema(sheetOf([['N'], [1]]), {
        n: { column: 'N', type: 'number', validate: later },
      });
      expect.unreachable();
    } catch (error) {
      expect(isExcelBridgeError(error) && error.code).toBe('UNSUPPORTED');
    }
  });

  it('coerces text, numbers and booleans the documented way', () => {
    const sheet = sheetOf([
      ['S', 'N', 'B', 'D'],
      [12, ' 3.5 ', 'TRUE', '2024-05-06T07:08:09'],
      [true, '1e3', 0, '2024-05-06'],
    ]);
    const { rows, errors } = readSheetWithSchema(sheet, {
      s: { column: 'S', type: 'string' },
      n: { column: 'N', type: 'number' },
      b: { column: 'B', type: 'boolean' },
      d: { column: 'D', type: 'date' },
    });
    expect(errors).toEqual([]);
    expect(rows).toEqual([
      { s: '12', n: 3.5, b: true, d: new Date(2024, 4, 6, 7, 8, 9) },
      { s: 'true', n: 1000, b: false, d: new Date(2024, 4, 6) },
    ]);
  });
});

describe('numeric text', () => {
  it('rejects a long run of digits followed by text in linear time', () => {
    const hostile = `${'9'.repeat(30_000)}x`;
    const sheet = sheetOf([['Amount'], [hostile]]);
    const started = performance.now();
    const { errors } = readSheetWithSchema(sheet, {
      amount: { column: 'Amount', type: 'number' },
    } as const);

    expect(errors).toMatchObject([{ reason: 'type' }]);
    expect(performance.now() - started).toBeLessThan(1000);
  });

  it.each(['1', '-1.5', '.5', '1.', '+2e10', '3.0E-2'])('reads %s as a number', text => {
    const { rows } = readSheetWithSchema(sheetOf([['Amount'], [text]]), {
      amount: { column: 'Amount', type: 'number', required: true },
    } as const);

    expect(rows[0].amount).toBe(Number(text));
  });
});
