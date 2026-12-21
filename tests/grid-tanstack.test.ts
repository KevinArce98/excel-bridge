import { describe, expect, it } from 'vitest';
import {
  createColumnHelper,
  createTable,
  getCoreRowModel,
  getExpandedRowModel,
  getFilteredRowModel,
  getGroupedRowModel,
  getPaginationRowModel,
  getSortedRowModel,
} from '@tanstack/table-core';
import type { ColumnDef, Table, TableOptions, TableState } from '@tanstack/table-core';
import * as v9 from 'tanstack-table-core-v9';
import { storeReactivityBindings } from 'tanstack-table-core-v9/store-reactivity-bindings';
import { ExcelReader, ExcelWriter, isExcelBridgeError, tanStackTableToSheet } from '../src';
import type { TanStackRowLike, TanStackTableLike } from '../src';

interface Person {
  id: number;
  name: string;
  team: string;
  age: number;
  born: Date | null;
  active: boolean;
  address: { city: string };
  tags: string[];
}

const people: Person[] = [
  {
    id: 1,
    name: 'Ann',
    team: 'red',
    age: 31,
    born: new Date(1993, 4, 1),
    active: true,
    address: { city: 'Lima' },
    tags: ['a', 'b'],
  },
  {
    id: 2,
    name: 'Bob',
    team: 'blue',
    age: 25,
    born: new Date(1999, 0, 2),
    active: false,
    address: { city: 'Quito' },
    tags: [],
  },
  {
    id: 3,
    name: 'Cid',
    team: 'red',
    age: 40,
    born: null,
    active: true,
    address: { city: 'Cusco' },
    tags: ['c'],
  },
  {
    id: 4,
    name: 'Dee',
    team: 'blue',
    age: 19,
    born: new Date(2005, 1, 4),
    active: false,
    address: { city: 'Lima' },
    tags: [],
  },
];

const column = createColumnHelper<Person>();

const peopleColumns = [
  column.display({ id: 'select', header: () => 'Select' }),
  column.accessor('name', { header: 'Name', size: 140 }),
  column.accessor('team', { header: 'Team', aggregationFn: 'count' }),
  column.accessor('age', { header: 'Age', aggregationFn: 'sum' }),
  column.accessor('born', { header: 'Born' }),
  column.accessor('active', { header: 'Active' }),
  column.accessor('address.city', {}),
  column.accessor(row => `${row.name} (${row.team})`, {
    id: 'label',
    header: () => 'Label',
    meta: { excelHeader: 'Name and team' },
  }),
] as ColumnDef<Person, unknown>[];

const makeTable = <Row>(
  options: Omit<TableOptions<Row>, 'getCoreRowModel'>,
  initialState: Partial<TableState> = {}
): Table<Row> => {
  const table = createTable<Row>({
    getCoreRowModel: getCoreRowModel(),
    getFilteredRowModel: getFilteredRowModel(),
    getSortedRowModel: getSortedRowModel(),
    getPaginationRowModel: getPaginationRowModel(),
    getGroupedRowModel: getGroupedRowModel(),
    getExpandedRowModel: getExpandedRowModel(),
    ...options,
    initialState,
    state: {},
    onStateChange: () => {},
    renderFallbackValue: null,
  });
  let state = table.initialState;
  table.setOptions(previous => ({
    ...previous,
    state,
    onStateChange: updater => {
      state = typeof updater === 'function' ? updater(state) : updater;
      table.setOptions(current => ({ ...current, state }));
    },
  }));
  return table;
};

const peopleTable = (initialState: Partial<TableState> = {}) =>
  makeTable<Person>({ data: people, columns: peopleColumns }, initialState);

const names = (rows: unknown[][]) => rows.slice(1).map(row => row[0]);

describe('tanStackTableToSheet with TanStack Table v8', () => {
  it('writes the visible data columns in order, with typed values and a bold header', () => {
    const sheet = tanStackTableToSheet(peopleTable());

    expect(sheet.data).toEqual([
      ['Name', 'Team', 'Age', 'Born', 'Active', 'address.city', 'Name and team'],
      ['Ann', 'red', 31, new Date(1993, 4, 1), true, 'Lima', 'Ann (red)'],
      ['Bob', 'blue', 25, new Date(1999, 0, 2), false, 'Quito', 'Bob (blue)'],
      ['Cid', 'red', 40, null, true, 'Cusco', 'Cid (red)'],
      ['Dee', 'blue', 19, new Date(2005, 1, 4), false, 'Lima', 'Dee (blue)'],
    ]);
    expect(sheet.styles).toEqual(
      Object.fromEntries(Array.from({ length: 7 }, (_, col) => [`0-${col}`, { bold: true }]))
    );
    expect(sheet.options).toEqual({
      freezePane: { row: 1 },
      autoFilter: { range: 'A1:G5' },
      columnWidths: [20, 21.43, 21.43, 21.43, 21.43, 21.43, 21.43],
    });
  });

  it('follows column visibility and order', () => {
    const sheet = tanStackTableToSheet(
      peopleTable({
        columnVisibility: { team: false, born: false, active: false, address_city: false },
        columnOrder: ['age', 'label', 'name'],
      })
    );

    expect(sheet.data[0]).toEqual(['Age', 'Name and team', 'Name']);
    expect(sheet.data[1]).toEqual([31, 'Ann (red)', 'Ann']);
  });

  it('puts pinned columns where the table shows them', () => {
    const sheet = tanStackTableToSheet(
      peopleTable({
        columnVisibility: { born: false, active: false, address_city: false },
        columnPinning: { left: ['label'], right: ['name'] },
      })
    );

    expect(sheet.data[0]).toEqual(['Name and team', 'Team', 'Age', 'Name']);
    expect(sheet.data[1]).toEqual(['Ann (red)', 'red', 31, 'Ann']);
  });

  it('keeps the filtered rows in sorted order across pages', () => {
    const table = peopleTable({ pagination: { pageIndex: 0, pageSize: 1 } });
    table.setSorting([{ id: 'age', desc: true }]);
    table.setColumnFilters([{ id: 'team', value: 'red' }]);

    expect(names(tanStackTableToSheet(table).data)).toEqual(['Cid', 'Ann']);
    expect(names(tanStackTableToSheet(table, { rows: 'all' }).data)).toEqual(['Cid', 'Ann']);
    expect(names(tanStackTableToSheet(table, { rows: 'page' }).data)).toEqual(['Cid']);
  });

  it('exports the selected rows that pass the filter, in sorted order', () => {
    const table = peopleTable({ pagination: { pageIndex: 0, pageSize: 1 } });
    table.setSorting([{ id: 'name', desc: true }]);
    table.setRowSelection({ '0': true, '1': true, '3': true });

    expect(names(tanStackTableToSheet(table, { rows: 'selected' }).data)).toEqual([
      'Dee',
      'Bob',
      'Ann',
    ]);

    table.setColumnFilters([{ id: 'team', value: 'blue' }]);
    expect(names(tanStackTableToSheet(table, { rows: 'selected' }).data)).toEqual(['Dee', 'Bob']);
  });

  it('writes each leaf row of a grouping once, collapsed or expanded', () => {
    const table = peopleTable({ grouping: ['team'] });

    const collapsed = tanStackTableToSheet(table).data;
    expect(collapsed[0].slice(0, 2)).toEqual(['Team', 'Name']);
    expect(collapsed.slice(1).map(row => row[1])).toEqual(['Ann', 'Cid', 'Bob', 'Dee']);

    table.toggleAllRowsExpanded(true);
    expect(tanStackTableToSheet(table).data).toEqual(collapsed);
  });

  it('keeps group rows with their values when groupRows is set', () => {
    const table = peopleTable({ grouping: ['team'] });

    const rows = tanStackTableToSheet(table, { groupRows: true }).data.slice(1);

    expect(rows.map(row => row.slice(0, 3))).toEqual([
      ['red', null, 71],
      ['red', 'Ann', 31],
      ['red', 'Cid', 40],
      ['blue', null, 44],
      ['blue', 'Bob', 25],
      ['blue', 'Dee', 19],
    ]);
  });

  it('writes the sub-rows of a collapsed parent', () => {
    interface Task {
      title: string;
      hours: number;
      subtasks?: Task[];
    }
    const task = createColumnHelper<Task>();
    const table = makeTable<Task>({
      data: [
        { title: 'Build', hours: 5, subtasks: [{ title: 'Design', hours: 2 }] },
        { title: 'Ship', hours: 1 },
      ],
      columns: [
        task.accessor('title', { header: 'Title' }),
        task.accessor('hours', { header: 'Hours' }),
      ] as ColumnDef<Task, unknown>[],
      getSubRows: row => row.subtasks,
    });

    expect(tanStackTableToSheet(table).data).toEqual([
      ['Title', 'Hours'],
      ['Build', 5],
      ['Design', 2],
      ['Ship', 1],
    ]);
  });

  it('uses the column id for a header that is not text', () => {
    const table = makeTable<Person>({
      data: people.slice(0, 1),
      columns: [column.accessor('age', { header: () => 'Years' })] as ColumnDef<Person, unknown>[],
    });

    expect(tanStackTableToSheet(table).data[0]).toEqual(['age']);
  });

  it('writes a workbook that reads back with typed cells, the filter and the frozen header', () => {
    const table = peopleTable();
    table.setSorting([{ id: 'age', desc: false }]);
    const bytes = new ExcelWriter().createWorkbookBuffer([
      tanStackTableToSheet(table, { name: 'People' }),
    ]);

    const sheet = new ExcelReader().parseFromBuffer(bytes).sheets[0];
    expect(sheet.name).toBe('People');
    expect(sheet.autoFilter).toEqual({ range: 'A1:G5' });
    expect(sheet.freezePane).toEqual({ row: 1 });
    expect(sheet.styles?.['0-0']?.bold).toBe(true);
    expect(sheet.data[1].map(cell => cell.type)).toEqual([
      'string',
      'string',
      'number',
      'date',
      'boolean',
      'string',
      'string',
    ]);
    expect(sheet.data[1][3].value).toEqual(new Date(2005, 1, 4));
  });

  it('throws INVALID_INPUT for an unknown rows option', () => {
    const run = () => tanStackTableToSheet(peopleTable(), { rows: 'visible' as unknown as 'all' });

    expect(run).toThrow(/rows must be 'all', 'page' or 'selected', not visible/);
    try {
      run();
    } catch (error) {
      expect(isExcelBridgeError(error) && error.code).toBe('INVALID_INPUT');
    }
  });
});

describe('tanStackTableToSheet with TanStack Table v9', () => {
  const v9Columns = [
    { id: 'select', header: () => 'Select' },
    { accessorKey: 'name', header: 'Name', size: 140 },
    { accessorKey: 'team', header: 'Team' },
    { accessorKey: 'age', header: 'Age' },
  ];

  it('reads a table built with the stock features', () => {
    const table = v9.constructTable({
      features: v9.tableFeatures({
        coreReactivityFeature: storeReactivityBindings(),
        columnVisibilityFeature: v9.columnVisibilityFeature,
        columnFilteringFeature: v9.columnFilteringFeature,
        rowSortingFeature: v9.rowSortingFeature,
        rowPaginationFeature: v9.rowPaginationFeature,
        rowSelectionFeature: v9.rowSelectionFeature,
        columnSizingFeature: v9.columnSizingFeature,
        filteredRowModel: v9.createFilteredRowModel(),
        sortedRowModel: v9.createSortedRowModel(),
        paginatedRowModel: v9.createPaginatedRowModel(),
        filterFns: v9.filterFns,
        sortFns: v9.sortFns,
      }),
      columns: v9Columns,
      data: people,
      initialState: {
        sorting: [{ id: 'age', desc: true }],
        pagination: { pageIndex: 0, pageSize: 2 },
      },
    });

    expect(tanStackTableToSheet(table).data).toEqual([
      ['Name', 'Team', 'Age'],
      ['Cid', 'red', 40],
      ['Ann', 'red', 31],
      ['Bob', 'blue', 25],
      ['Dee', 'blue', 19],
    ]);
    expect(names(tanStackTableToSheet(table, { rows: 'page' }).data)).toEqual(['Cid', 'Ann']);
    expect(tanStackTableToSheet(table).options?.columnWidths).toEqual([20, 21.43, 21.43]);

    table.setRowSelection({ '1': true });
    expect(names(tanStackTableToSheet(table, { rows: 'selected' }).data)).toEqual(['Bob']);
  });

  it('puts pinned columns and grouped rows where the table shows them', () => {
    const table = v9.constructTable({
      features: v9.tableFeatures({
        coreReactivityFeature: storeReactivityBindings(),
        columnPinningFeature: v9.columnPinningFeature,
        columnGroupingFeature: v9.columnGroupingFeature,
        groupedRowModel: v9.createGroupedRowModel(),
      }),
      columns: v9Columns,
      data: people,
      initialState: { columnPinning: { start: ['age'], end: ['name'] }, grouping: ['team'] },
    });

    expect(tanStackTableToSheet(table).data).toEqual([
      ['Age', 'Team', 'Name'],
      [31, 'red', 'Ann'],
      [40, 'red', 'Cid'],
      [25, 'blue', 'Bob'],
      [19, 'blue', 'Dee'],
    ]);
  });

  it('reads a table without optional features', () => {
    const table = v9.constructTable({
      features: v9.tableFeatures({ coreReactivityFeature: storeReactivityBindings() }),
      columns: v9Columns,
      data: people.slice(0, 2),
    });

    const sheet = tanStackTableToSheet(table, { rows: 'selected' });
    expect(sheet.data).toEqual([['Name', 'Team', 'Age']]);
    expect(sheet.options).toEqual({ freezePane: { row: 1 }, autoFilter: { range: 'A1:C1' } });
    expect(names(tanStackTableToSheet(table).data)).toEqual(['Ann', 'Bob']);
  });
});

describe('tanStackTableToSheet values and options', () => {
  const stubRow = (id: string, values: Record<string, unknown>): TanStackRowLike => ({
    id,
    getValue: columnId => values[columnId],
    getLeafRows: () => [],
  });

  const stubTable = (rows: TanStackRowLike[], ids: string[]): TanStackTableLike => ({
    getAllLeafColumns: () => ids.map(id => ({ id, accessorFn: () => null, columnDef: {} })),
    getRowModel: () => ({ rows }),
  });

  it('turns values that are not cells into text, and empty text, bad numbers and bad dates into empty cells', () => {
    const symbol = Symbol('s');
    const formulaLike = { formula: 'SUM(A1:A2)' };
    const sheet = tanStackTableToSheet(
      stubTable(
        [
          stubRow('1', {
            a: Number.NaN,
            b: Infinity,
            c: new Date(Number.NaN),
            d: undefined,
            e: 10n,
            f: formulaLike,
            g: ['x', null, 3],
            h: symbol,
            i: '=1+1',
            j: '',
          }),
        ],
        ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j']
      )
    );

    expect(sheet.data[1]).toEqual([
      null,
      null,
      null,
      null,
      '10',
      '[object Object]',
      'x, , 3',
      'Symbol(s)',
      '=1+1',
      null,
    ]);
  });

  it('applies the sheet options', () => {
    const table = stubTable([stubRow('1', { a: 1, b: 2 })], ['a', 'b']);

    expect(
      tanStackTableToSheet(table, {
        name: 'Data',
        headerStyle: { background: '#FFFF00' },
        autoWidth: true,
      })
    ).toEqual({
      data: [
        ['a', 'b'],
        [1, 2],
      ],
      styles: { '0-0': { background: '#FFFF00' }, '0-1': { background: '#FFFF00' } },
      options: {
        name: 'Data',
        freezePane: { row: 1 },
        autoFilter: { range: 'A1:B2' },
        autoWidth: true,
      },
    });
    expect(
      tanStackTableToSheet(table, { headerStyle: false, freezeHeader: false, autoFilter: false })
    ).toEqual({
      data: [
        ['a', 'b'],
        [1, 2],
      ],
      options: {},
    });
  });

  it('reads pinned columns without left or right pins', () => {
    const table: TanStackTableLike = {
      ...stubTable([stubRow('1', { a: 1, b: 2 })], ['a', 'b']),
      getCenterVisibleLeafColumns: () => [{ id: 'b', accessorFn: () => null, columnDef: {} }],
    };

    expect(tanStackTableToSheet(table).data).toEqual([['b'], [2]]);
  });

  it('leaves out the filter and widths when no column has data', () => {
    const sheet = tanStackTableToSheet(stubTable([stubRow('1', {})], []));

    expect(sheet).toEqual({ data: [[], []], options: { freezePane: { row: 1 } } });
  });

  it('converts pixel widths to Excel widths and caps them', () => {
    const table: TanStackTableLike = {
      getAllLeafColumns: () =>
        [0, 70, 100, 5000, Number.NaN].map((size, index) => ({
          id: `c${index}`,
          accessorFn: () => null,
          columnDef: {},
          getSize: () => size,
        })),
      getRowModel: () => ({ rows: [] }),
    };

    expect(tanStackTableToSheet(table).options?.columnWidths).toEqual([undefined, 10, 14.29, 255]);
  });
});
