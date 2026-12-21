import { describe, expect, it } from 'vitest';
import { ExcelReader, ExcelWriter, isExcelBridgeError, muiDataGridToSheet } from '../src';
import type { MuiDataGridApiRefLike, MuiDataGridColumnLike } from '../src';

interface Product {
  id: number;
  product: string;
  price: number;
  added: Date;
  inStock: boolean;
}

const products: Product[] = [
  { id: 1, product: 'Desk', price: 250, added: new Date(2024, 3, 1), inStock: true },
  { id: 2, product: 'Lamp', price: 35.5, added: new Date(2024, 4, 2), inStock: false },
  { id: 3, product: 'Chair', price: 120, added: new Date(2024, 5, 3), inStock: true },
];

const columns: MuiDataGridColumnLike[] = [
  { field: '__check__', type: 'custom', computedWidth: 50 },
  { field: 'product', headerName: 'Product', computedWidth: 140 },
  { field: 'price', headerName: 'Price', type: 'number', computedWidth: 100 },
  { field: 'added', type: 'date', computedWidth: 100 },
  { field: 'inStock', headerName: 'In stock', type: 'boolean', computedWidth: 100 },
  { field: 'notes', headerName: 'Notes', disableExport: true, computedWidth: 100 },
  { field: 'actions', type: 'actions', computedWidth: 80 },
];

interface GridState {
  sortedIds?: number[];
  filteredRowsLookup?: Record<string, boolean>;
  selected?: number[];
  nodeTypes?: Record<number, string>;
}

const apiRefFor = ({
  sortedIds = [1, 2, 3],
  filteredRowsLookup = {},
  selected = [],
  nodeTypes = {},
}: GridState = {}): MuiDataGridApiRefLike => {
  const rowsById = new Map(products.map(product => [product.id, product]));
  const valueOf = (row: unknown, field: string): unknown => {
    const product = row as Product;
    return field === 'price'
      ? product.price * 1
      : (product as unknown as Record<string, unknown>)[field];
  };
  return {
    current: {
      state: { filter: { filteredRowsLookup } },
      getVisibleColumns: () => columns,
      getSortedRowIds: () => sortedIds,
      getRowNode: id => ({ type: nodeTypes[Number(id)] ?? 'leaf' }),
      getRow: id => rowsById.get(Number(id)) ?? { product: `Group ${id}` },
      getRowValue: (row, column) => valueOf(row, column.field),
      getRowFormattedValue: (row, column) => {
        const value = valueOf(row, column.field);
        if (column.type === 'number') return `$${String(value)}`;
        if (value instanceof Date) return value.toISOString().slice(0, 10);
        return value;
      },
      getSelectedRows: () => new Map(selected.map(id => [id, rowsById.get(id)])),
    },
  };
};

const productNames = (rows: unknown[][]) => rows.slice(1).map(row => row[0]);

describe('muiDataGridToSheet', () => {
  it('writes the exported columns and the filtered rows in sorted order', () => {
    const sheet = muiDataGridToSheet(
      apiRefFor({ sortedIds: [3, 2, 1], filteredRowsLookup: { 2: false, 3: true } })
    );

    expect(sheet).toEqual({
      data: [
        ['Product', 'Price', 'added', 'In stock'],
        ['Chair', 120, new Date(2024, 5, 3), true],
        ['Desk', 250, new Date(2024, 3, 1), true],
      ],
      styles: {
        '0-0': { bold: true },
        '0-1': { bold: true },
        '0-2': { bold: true },
        '0-3': { bold: true },
      },
      options: {
        freezePane: { row: 1 },
        autoFilter: { range: 'A1:D3' },
        columnWidths: [20, 14.29, 14.29, 14.29],
      },
    });
  });

  it('writes the formatted values with formatted', () => {
    expect(muiDataGridToSheet(apiRefFor(), { formatted: true }).data[2]).toEqual([
      'Lamp',
      '$35.5',
      '2024-05-02',
      false,
    ]);
  });

  it('writes the selected rows that pass the filter with selectedOnly', () => {
    const apiRef = apiRefFor({
      sortedIds: [3, 2, 1],
      selected: [1, 2],
      filteredRowsLookup: { 2: false },
    });

    expect(productNames(muiDataGridToSheet(apiRef, { selectedOnly: true }).data)).toEqual(['Desk']);
    expect(productNames(muiDataGridToSheet(apiRef).data)).toEqual(['Chair', 'Desk']);
  });

  it('leaves out group, footer and skeleton rows unless groupRows keeps the groups', () => {
    const state: GridState = {
      sortedIds: [10, 1, 2, 11, 12],
      nodeTypes: { 10: 'group', 11: 'footer', 12: 'skeletonRow' },
    };

    expect(productNames(muiDataGridToSheet(apiRefFor(state)).data)).toEqual(['Desk', 'Lamp']);
    expect(productNames(muiDataGridToSheet(apiRefFor(state), { groupRows: true }).data)).toEqual([
      'Group 10',
      'Desk',
      'Lamp',
    ]);
  });

  it('writes a workbook that reads back with typed cells', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      muiDataGridToSheet(apiRefFor(), { name: 'Products', headerStyle: false }),
    ]);

    const sheet = new ExcelReader().parseFromBuffer(bytes).sheets[0];
    expect(sheet.name).toBe('Products');
    expect(sheet.styles?.['0-0']).toBeUndefined();
    expect(sheet.data[1].map(cell => cell.type)).toEqual(['string', 'number', 'date', 'boolean']);
  });

  it('throws INVALID_INPUT when the grid has not rendered', () => {
    const run = () => muiDataGridToSheet({ current: null });

    expect(run).toThrow(/apiRef\.current is null/);
    try {
      run();
    } catch (error) {
      expect(isExcelBridgeError(error) && error.code).toBe('INVALID_INPUT');
    }
  });
});
