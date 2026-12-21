import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { Window } from 'happy-dom';
import { AllCommunityModule, ModuleRegistry, createGrid } from 'ag-grid-community';
import type { GridApi, GridOptions } from 'ag-grid-community';
import { ExcelReader, ExcelWriter, agGridToSheet } from '../src';
import type { AgGridApiLike, AgGridColumnLike, AgGridRowNodeLike } from '../src';

interface Order {
  id: number;
  customer: string;
  total: number;
  placed: Date | null;
  paid: boolean;
}

const orders: Order[] = [
  { id: 1, customer: 'Acme', total: 1200, placed: new Date(2024, 0, 15), paid: true },
  { id: 2, customer: 'Globex', total: 480.5, placed: new Date(2024, 1, 3), paid: false },
  { id: 3, customer: 'Initech', total: 75, placed: null, paid: true },
  { id: 4, customer: 'Umbrella', total: 3100, placed: new Date(2024, 2, 9), paid: false },
];

const browser = new Window({ url: 'http://localhost/' });
const DOM_GLOBALS = [
  'window',
  'document',
  'navigator',
  'HTMLElement',
  'Element',
  'Node',
  'Event',
  'MouseEvent',
  'KeyboardEvent',
  'CustomEvent',
  'getComputedStyle',
  'requestAnimationFrame',
  'cancelAnimationFrame',
  'ResizeObserver',
  'MutationObserver',
  'IntersectionObserver',
];

const grids: GridApi[] = [];

beforeAll(() => {
  const scope = browser as unknown as Record<string, unknown>;
  for (const name of DOM_GLOBALS) {
    const value = scope[name];
    vi.stubGlobal(
      name,
      typeof value === 'function' && /^[a-z]/.test(name) ? value.bind(browser) : value
    );
  }
  ModuleRegistry.registerModules([AllCommunityModule]);
});

afterEach(() => {
  grids.splice(0).forEach(api => api.destroy());
});

afterAll(async () => {
  vi.unstubAllGlobals();
  await browser.happyDOM.close();
});

const makeGrid = (options: Partial<GridOptions<Order>> = {}): GridApi<Order> => {
  const element = document.createElement('div');
  document.body.appendChild(element);
  const api = createGrid<Order>(element, {
    rowData: orders,
    getRowId: ({ data }) => String(data.id),
    defaultColDef: { filter: true },
    columnDefs: [
      { field: 'customer', width: 140 },
      { field: 'total', headerName: 'Total (USD)', valueFormatter: ({ value }) => `$${value}` },
      { field: 'placed', cellDataType: 'date' },
      { field: 'paid' },
      { field: 'id', hide: true },
      {
        colId: 'tax',
        headerValueGetter: () => 'Tax',
        valueGetter: ({ data }) => (data ? data.total * 0.1 : null),
      },
    ],
    ...options,
  });
  grids.push(api as GridApi);
  return api;
};

const customers = (rows: unknown[][]) => rows.slice(1).map(row => row[0]);

describe('agGridToSheet with AG Grid Community', () => {
  it('writes the displayed columns with typed values from the value getters', () => {
    const sheet = agGridToSheet(makeGrid());

    expect(sheet.data).toEqual([
      ['Customer', 'Total (USD)', 'Placed', 'Paid', 'Tax'],
      ['Acme', 1200, new Date(2024, 0, 15), true, 120],
      ['Globex', 480.5, new Date(2024, 1, 3), false, 48.050000000000004],
      ['Initech', 75, null, true, 7.5],
      ['Umbrella', 3100, new Date(2024, 2, 9), false, 310],
    ]);
    expect(sheet.styles?.['0-4']).toEqual({ bold: true });
    expect(sheet.options).toEqual({
      freezePane: { row: 1 },
      autoFilter: { range: 'A1:E5' },
      columnWidths: [20, 28.57, 28.57, 28.57, 28.57],
    });
  });

  it('follows moved and hidden columns', () => {
    const api = makeGrid();
    api.moveColumns(['tax'], 0);
    api.setColumnsVisible(['paid', 'placed'], false);
    api.setColumnsVisible(['id'], true);

    expect(agGridToSheet(api).data.slice(0, 2)).toEqual([
      ['Tax', 'Customer', 'Total (USD)', 'Id'],
      [120, 'Acme', 1200, 1],
    ]);
  });

  it('leaves out the selection checkbox column', () => {
    const api = makeGrid({ rowSelection: { mode: 'multiRow' } });

    expect(api.getAllDisplayedColumns()[0].getColId()).toMatch(/^ag-Grid-SelectionColumn/);
    expect(agGridToSheet(api).data[0]).toEqual([
      'Customer',
      'Total (USD)',
      'Placed',
      'Paid',
      'Tax',
    ]);
  });

  it('keeps the rows that pass the filter, in sorted order, across pages', async () => {
    const api = makeGrid({
      pagination: true,
      paginationPageSize: 1,
      paginationPageSizeSelector: false,
    });
    api.applyColumnState({ state: [{ colId: 'total', sort: 'desc' }] });
    await api.setColumnFilterModel('total', {
      filterType: 'number',
      type: 'greaterThan',
      filter: 100,
    });
    api.onFilterChanged();

    expect(api.paginationGetPageSize()).toBe(1);
    expect(customers(agGridToSheet(api).data)).toEqual(['Umbrella', 'Acme', 'Globex']);
  });

  it('writes the formatted values with formatted', () => {
    const sheet = agGridToSheet(makeGrid(), { formatted: true });

    expect(sheet.data[1]).toEqual(['Acme', '$1200', '2024-01-15', 'true', '120']);
  });

  it('writes the selected rows in sorted order with selectedOnly', () => {
    const api = makeGrid({ rowSelection: { mode: 'multiRow' } });
    api.applyColumnState({ state: [{ colId: 'customer', sort: 'desc' }] });
    api.forEachNode(node => node.setSelected(['1', '2', '4'].includes(node.id ?? '')));

    expect(customers(agGridToSheet(api, { selectedOnly: true }).data)).toEqual([
      'Umbrella',
      'Globex',
      'Acme',
    ]);
    expect(customers(agGridToSheet(api).data)).toHaveLength(4);
  });

  it('writes a workbook that reads back with typed cells', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      agGridToSheet(makeGrid(), { name: 'Orders' }),
    ]);

    const sheet = new ExcelReader().parseFromBuffer(bytes).sheets[0];
    expect(sheet.name).toBe('Orders');
    expect(sheet.autoFilter).toEqual({ range: 'A1:E5' });
    expect(sheet.columnWidths?.[0]).toBe(20);
    expect(sheet.data[1].map(cell => cell.type)).toEqual([
      'string',
      'number',
      'date',
      'boolean',
      'number',
    ]);
  });
});

describe('agGridToSheet with a grid that has group rows', () => {
  interface Node extends AgGridRowNodeLike {
    values: Record<string, unknown>;
    selected?: boolean;
  }

  const nodes: Node[] = [
    { group: true, values: { team: 'red', total: 30 } },
    { values: { team: 'red', total: 10 }, selected: true },
    { values: { team: 'red', total: 20 } },
  ];

  const column = (id: string): AgGridColumnLike => ({ getColId: () => id });

  const api: AgGridApiLike<Node> = {
    getAllDisplayedColumns: () => [
      column('ag-Grid-RowNumbersColumn'),
      column('team'),
      column('total'),
    ],
    getDisplayNameForColumn: displayed => displayed.getColId().toUpperCase(),
    forEachNodeAfterFilterAndSort: callback => nodes.forEach(callback),
    getCellValue: ({ rowNode, colKey }) =>
      rowNode.values[typeof colKey === 'string' ? colKey : colKey.getColId()],
    getSelectedNodes: () => nodes.filter(node => node.selected),
  };

  it('leaves out group rows and built-in columns by default', () => {
    expect(agGridToSheet(api)).toEqual({
      data: [
        ['TEAM', 'TOTAL'],
        ['red', 10],
        ['red', 20],
      ],
      styles: { '0-0': { bold: true }, '0-1': { bold: true } },
      options: { freezePane: { row: 1 }, autoFilter: { range: 'A1:B3' } },
    });
  });

  it('keeps group rows with groupRows', () => {
    expect(agGridToSheet(api, { groupRows: true }).data.slice(1)).toEqual([
      ['red', 30],
      ['red', 10],
      ['red', 20],
    ]);
    expect(agGridToSheet(api, { groupRows: true, selectedOnly: true }).data.slice(1)).toEqual([
      ['red', 10],
    ]);
  });
});
