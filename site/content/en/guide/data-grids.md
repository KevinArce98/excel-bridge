---
title: Export a data grid
description: Turn what a TanStack Table, AG Grid or MUI X Data Grid shows into a sheet in one call, with its visible columns, its filtered and sorted rows and typed values.
group: Guide
groupOrder: 2
order: 6.7
---

# Export a data grid

Three functions turn the current state of a data grid into the `ExcelData` the writer takes, so an export button writes what the user sees:

| Function | Grid | Pass it |
| --- | --- | --- |
| `tanStackTableToSheet(table, options?)` | TanStack Table v8 and v9 | The table instance. |
| `agGridToSheet(api, options?)` | AG Grid 32 and later | The `GridApi`. |
| `muiDataGridToSheet(apiRef, options?)` | MUI X Data Grid v7, v8 and v9 | The `apiRef`. |

Each one writes:

- the visible columns in the order the grid shows them, with the grid's column titles;
- the rows that pass the filters, in sorted order, from every page;
- the values the grid's value getters return, with numbers, booleans and dates kept as numbers, booleans and dates;
- a bold header row that is frozen and has an autofilter;
- the column widths the grid uses.

excel-bridge does not depend on any grid library. Each function reads a few methods of the object you pass, listed in its section, and importing one does not ship the others or the writer.

AG Grid Community has no Excel export of its own (it is an Enterprise feature), so `agGridToSheet` is a way to give a Community grid one. The test suite runs `tanStackTableToSheet` on real TanStack Table 8 and 9 tables and `agGridToSheet` on a real AG Grid Community 37 grid. `muiDataGridToSheet` is tested on an object with the same methods, whose names and types were checked against MUI X Data Grid 7, 8 and 9.

## Options

| Option | Default | Effect |
| --- | --- | --- |
| `name` | none | The sheet name. |
| `headerStyle` | `true` | The header row's `CellStyle`, `true` for bold or `false` for none. |
| `freezeHeader` | `true` | Freeze the header row. |
| `autoFilter` | `true` | An autofilter on the header row, over every written row. |
| `autoWidth` | `false` | Size the columns from their content, like the writer's `autoWidth`, instead of from the grid's widths. |
| `groupRows` | `false` | Keep the group rows a grid adds when it groups rows. |
| `formatted` | `false` | AG Grid and MUI: write the text the grid's value formatters show, instead of the values. |
| `selectedOnly` | `false` | AG Grid and MUI: write only the selected rows. |
| `rows` | `'all'` | TanStack Table: `'all'`, `'page'` or `'selected'`. |

The result is an ordinary `ExcelData`, so you can add `styles`, `conditionalFormats` or more sheets before you write it.

## What gets written

| Grid value | Cell |
| --- | --- |
| Text, number, boolean, `Date` | The same value. Text is always text: `=1+1` is not run as a formula. |
| `null`, `undefined`, empty text | An empty cell. |
| `NaN`, `Infinity`, an invalid `Date` | An empty cell. |
| An array | Its items joined with `, `. |
| Anything else | `String(value)`. |

- A width in pixels becomes `pixels / 7`, which Excel shows at about the same pixel width with Calibri 11, the workbook's default font. Widths are capped at 255.
- Rows inside a collapsed group or under a collapsed parent are written too, so the file holds every row that passes the filters, not only the expanded ones. Each row is written once.
- A group row is left out unless you set `groupRows`. With it, the group row comes before its rows, with the values the grid gives it, such as the grouping value and aggregates.
- With `selectedOnly` or `rows: 'selected'`, a selected row that the filters hide is not written.

> [!LIMIT]
> Column group headers, pinned rows, cell colours and anything a cell renderer draws are not written. A grid that loads rows from a server writes only the rows it holds.

## TanStack Table

`table` is what `useReactTable`, `createSolidTable`, `useVueTable` or `createTable` returns in v8, or what `useTable` returns in v9. For the columns, the function reads the pinned and unpinned visible columns (`getLeftVisibleLeafColumns()`, `getCenterVisibleLeafColumns()` and `getRightVisibleLeafColumns()` in v8, `getStartVisibleLeafColumns()` and `getEndVisibleLeafColumns()` for the pins in v9), or `getVisibleLeafColumns()`, or `getAllLeafColumns()`, whichever the table has. For the rows, it reads `getPrePaginationRowModel()` in v8 or `getPrePaginatedRowModel()` in v9, `getRowModel()`, and on each row `getValue`, `getLeafRows`, `getIsGrouped` and `getIsSelected`. The example below runs with a small object that has the methods it needs, in place of a table:

```ts title="tanstack-table.ts"
import { ExcelWriter, tanStackTableToSheet } from 'excel-bridge';
import type { TanStackTableLike } from 'excel-bridge';

const people = [
  { name: 'Ann', team: 'Red', age: 31 },
  { name: 'Bob', team: 'Blue', age: 25 },
];
const fields = ['name', 'team', 'age'] as const;

const table: TanStackTableLike = {
  getAllLeafColumns: () =>
    fields.map(id => ({ id, accessorFn: () => null, columnDef: { accessorKey: id }, getSize: () => 140 })),
  getRowModel: () => ({
    rows: people.map((person, index) => ({
      id: String(index),
      getValue: (columnId: string) => person[columnId as (typeof fields)[number]],
      getLeafRows: () => [],
    })),
  }),
};

const sheet = tanStackTableToSheet(table, { name: 'People', rows: 'all' });
const bytes = new ExcelWriter().createWorkbookBuffer([sheet]);
```

- `rows: 'all'` writes the rows after filtering, grouping and sorting, before pagination. `'page'` writes the current page, and `'selected'` the selected rows among `'all'`.
- A column without an accessor, such as a selection checkbox or an actions column, is left out.
- The header is `meta.excelHeader` when it is text, otherwise `header` when it is text, otherwise `accessorKey`, otherwise the column `id`. A `header` that renders markup cannot be read, so give that column `meta: { excelHeader: 'Title' }`.
- The width is `column.getSize()`. TanStack Table gives every column 150 pixels unless you set `size`; set `autoWidth: true` to size the columns from their content.

## AG Grid

`api` is the `GridApi` that `createGrid` returns, or that `onGridReady` and the React `gridRef.current.api` give you. The function reads `getAllDisplayedColumns()`, `getDisplayNameForColumn(column, null)`, `forEachNodeAfterFilterAndSort()`, `getCellValue({ rowNode, colKey, useFormatter })`, `getSelectedNodes()`, and on each column `getColId()` and `getActualWidth()`. The example runs with a small object that has those methods, in place of a grid:

```ts title="ag-grid.ts"
import { ExcelWriter, agGridToSheet } from 'excel-bridge';
import type { AgGridApiLike } from 'excel-bridge';

const orders = [
  { customer: 'Acme', total: 1200, placed: new Date(2024, 0, 15) },
  { customer: 'Globex', total: 480.5, placed: new Date(2024, 1, 3) },
];
const nodes = orders.map(data => ({ group: false, data }));
const columns = ['customer', 'total', 'placed'].map(id => ({
  getColId: () => id,
  getActualWidth: () => 140,
}));

const api: AgGridApiLike<(typeof nodes)[number]> = {
  getAllDisplayedColumns: () => columns,
  getDisplayNameForColumn: column => column.getColId().toUpperCase(),
  forEachNodeAfterFilterAndSort: callback => nodes.forEach(callback),
  getCellValue: ({ rowNode, colKey }) => rowNode.data[colKey as keyof (typeof orders)[number]],
  getSelectedNodes: () => [],
};

const sheet = agGridToSheet(api, { name: 'Orders' });
const bytes = new ExcelWriter().createWorkbookBuffer([sheet]);
```

- The selection checkbox column and the row number column that AG Grid adds are left out.
- A row with `node.group` set is a group row.
- It needs the Client-Side Row Model, the grid's default. If you register AG Grid's modules one by one instead of `AllCommunityModule`, register `ClientSideRowModelApiModule`, `CellApiModule` and `ColumnApiModule`, and `RowSelectionModule` for `selectedOnly`.

## MUI X Data Grid

`apiRef` is the ref from `useGridApiRef()` that you pass to `<DataGrid apiRef={apiRef} />`. Call the function after the grid has rendered, for example in a click handler; before that, `apiRef.current` is `null` and the function throws an `ExcelBridgeError` with the code `INVALID_INPUT`. It reads `getVisibleColumns()`, `getSortedRowIds()`, `state.filter.filteredRowsLookup`, `getRowNode(id)`, `getRow(id)`, `getRowValue(row, column)`, `getRowFormattedValue(row, column)` and `getSelectedRows()`. The example runs with a small object that has those methods, in place of a grid:

```ts title="mui-data-grid.ts"
import { ExcelWriter, muiDataGridToSheet } from 'excel-bridge';
import type { MuiDataGridApiRefLike } from 'excel-bridge';

const products = new Map([
  [1, { product: 'Desk', price: 250 }],
  [2, { product: 'Lamp', price: 35.5 }],
  [3, { product: 'Chair', price: 120 }],
]);
const valueOf = (row: unknown, field: string) => (row as Record<string, unknown>)[field];

const apiRef: MuiDataGridApiRefLike = {
  current: {
    state: { filter: { filteredRowsLookup: { 2: false } } },
    getVisibleColumns: () => [
      { field: '__check__' },
      { field: 'product', headerName: 'Product', computedWidth: 140 },
      { field: 'price', headerName: 'Price', type: 'number', computedWidth: 90 },
    ],
    getSortedRowIds: () => [3, 2, 1],
    getRowNode: () => ({ type: 'leaf' }),
    getRow: id => products.get(Number(id)),
    getRowValue: (row, column) => valueOf(row, column.field),
    getRowFormattedValue: (row, column) => String(valueOf(row, column.field)),
    getSelectedRows: () => new Map(),
  },
};

const sheet = muiDataGridToSheet(apiRef, { name: 'Products' });
const bytes = new ExcelWriter().createWorkbookBuffer([sheet]);
```

- The checkbox selection column, `actions` columns and columns with `disableExport: true` are left out, as in the grid's own CSV export.
- The header is `headerName`, or `field` without one.
- The columns come in the order of `getVisibleColumns()`, as in the grid's CSV export, so a column pinned with the Pro plan keeps its place in that order.
- A row whose node `type` is not `'leaf'` is left out, unless it is a `'group'` row and you set `groupRows`.

## Download the file

In the browser, give the sheet to `createWorkbook` and the `Blob` to `downloadXlsx`. Build it in the click handler, so the export reads the grid as it is at that moment:

```ts title="export-button.ts" run=false
import { ExcelWriter, agGridToSheet, downloadXlsx } from 'excel-bridge';
import type { AgGridApiLike } from 'excel-bridge';

export function exportOrders(api: AgGridApiLike) {
  const sheet = agGridToSheet(api, { name: 'Orders', selectedOnly: api.getSelectedNodes().length > 0 });
  downloadXlsx(new ExcelWriter().createWorkbook([sheet]), 'orders');
}
```
