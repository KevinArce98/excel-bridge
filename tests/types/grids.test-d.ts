import { describe, expectTypeOf, it } from 'vitest';
import type { Table } from '@tanstack/table-core';
import type { GridApi } from 'ag-grid-community';
import { agGridToSheet, muiDataGridToSheet, tanStackTableToSheet } from '../../src';
import type {
  AgGridApiLike,
  ExcelData,
  MuiDataGridApiRefLike,
  TanStackTableLike,
  TanStackTableToSheetOptions,
} from '../../src';

interface Person {
  name: string;
  born: Date;
  age: number;
}

declare const table: Table<Person>;
declare const gridApi: GridApi<Person>;
declare const apiRef: MuiDataGridApiRefLike;

describe('grid adapters', () => {
  it('take a real TanStack Table v8 table', () => {
    expectTypeOf(tanStackTableToSheet(table, { rows: 'selected' })).toEqualTypeOf<ExcelData>();
  });

  it('take a real AG Grid GridApi', () => {
    expectTypeOf(
      agGridToSheet(gridApi, { formatted: true, selectedOnly: true })
    ).toEqualTypeOf<ExcelData>();
  });

  it('accept the real objects where their structural types are expected', () => {
    const tanStack: TanStackTableLike = table;
    const agGrid: AgGridApiLike = gridApi;
    expectTypeOf(tanStack).toMatchTypeOf<TanStackTableLike>();
    expectTypeOf(agGrid).toMatchTypeOf<AgGridApiLike>();
  });

  it('take a MUI apiRef', () => {
    expectTypeOf(muiDataGridToSheet(apiRef, { groupRows: true })).toEqualTypeOf<ExcelData>();
  });

  it('limit rows to all, page or selected', () => {
    expectTypeOf<NonNullable<TanStackTableToSheetOptions['rows']>>().toEqualTypeOf<
      'all' | 'page' | 'selected'
    >();
  });
});
