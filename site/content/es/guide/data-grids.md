---
title: Exporta una tabla de datos
description: Convierte lo que muestra una tabla de TanStack Table, AG Grid o MUI X Data Grid en una hoja con una sola llamada, con sus columnas visibles, sus filas filtradas y ordenadas, y valores con tipo.
group: Guía
groupOrder: 2
order: 6.7
---

# Exporta una tabla de datos

Tres funciones convierten el estado actual de una tabla de datos en el `ExcelData` que recibe el escritor, así que un botón de exportar escribe lo que el usuario ve:

| Función | Tabla | Recibe |
| --- | --- | --- |
| `tanStackTableToSheet(table, options?)` | TanStack Table v8 y v9 | La instancia de la tabla. |
| `agGridToSheet(api, options?)` | AG Grid 32 y posteriores | El `GridApi`. |
| `muiDataGridToSheet(apiRef, options?)` | MUI X Data Grid v7, v8 y v9 | El `apiRef`. |

Cada una escribe:

- las columnas visibles en el orden en que la tabla las muestra, con sus títulos;
- las filas que pasan los filtros, en orden, de todas las páginas;
- los valores que devuelven los *value getters* de la tabla, y los números, booleanos y fechas siguen siendo números, booleanos y fechas;
- una fila de encabezado en negrita, inmovilizada y con autofiltro;
- los anchos de columna que usa la tabla.

excel-bridge no depende de ninguna biblioteca de tablas. Cada función lee unos pocos métodos del objeto que le pasas, que se indican en su sección, e importar una no incluye las otras ni el escritor.

AG Grid Community no trae exportación a Excel propia (es una función de Enterprise), así que `agGridToSheet` es una forma de dársela a una tabla Community. Las pruebas ejecutan `tanStackTableToSheet` sobre tablas reales de TanStack Table 8 y 9, y `agGridToSheet` sobre una tabla real de AG Grid Community 37. `muiDataGridToSheet` se prueba con un objeto que tiene los mismos métodos, cuyos nombres y tipos se comprobaron contra MUI X Data Grid 7, 8 y 9.

## Opciones

| Opción | Por defecto | Efecto |
| --- | --- | --- |
| `name` | ninguno | El nombre de la hoja. |
| `headerStyle` | `true` | El `CellStyle` de la fila de encabezado, `true` para negrita o `false` para ninguno. |
| `freezeHeader` | `true` | Inmoviliza la fila de encabezado. |
| `autoFilter` | `true` | Un autofiltro en la fila de encabezado, sobre todas las filas escritas. |
| `autoWidth` | `false` | Ajusta el ancho de las columnas a su contenido, como el `autoWidth` del escritor, en lugar de usar los anchos de la tabla. |
| `groupRows` | `false` | Conserva las filas de grupo que añade la tabla al agrupar filas. |
| `formatted` | `false` | AG Grid y MUI: escribe el texto que muestran los *value formatters* de la tabla en lugar de los valores. |
| `selectedOnly` | `false` | AG Grid y MUI: escribe solo las filas seleccionadas. |
| `rows` | `'all'` | TanStack Table: `'all'`, `'page'` o `'selected'`. |

El resultado es un `ExcelData` normal, así que puedes añadirle `styles`, `conditionalFormats` u otras hojas antes de escribirlo.

## Qué se escribe

| Valor de la tabla | Celda |
| --- | --- |
| Texto, número, booleano, `Date` | El mismo valor. El texto siempre es texto: `=1+1` no se ejecuta como fórmula. |
| `null`, `undefined`, texto vacío | Una celda vacía. |
| `NaN`, `Infinity`, una `Date` no válida | Una celda vacía. |
| Un array | Sus elementos unidos con `, `. |
| Cualquier otra cosa | `String(value)`. |

- Un ancho en píxeles pasa a `píxeles / 7`, que Excel muestra con más o menos el mismo ancho en píxeles con Calibri 11, la fuente por defecto del libro. Los anchos tienen un máximo de 255.
- También se escriben las filas de un grupo contraído o de un padre contraído, así que el archivo tiene todas las filas que pasan los filtros, no solo las expandidas. Cada fila se escribe una vez.
- Una fila de grupo se omite salvo que actives `groupRows`. Con ella, la fila de grupo va antes que sus filas, con los valores que le da la tabla, como el valor por el que se agrupa y los agregados.
- Con `selectedOnly` o `rows: 'selected'`, una fila seleccionada que los filtros ocultan no se escribe.

> [!LIMIT]
> No se escriben los encabezados de grupos de columnas, las filas fijadas, los colores de las celdas ni lo que dibuja un *cell renderer*. Una tabla que carga las filas desde un servidor escribe solo las filas que tiene.

## TanStack Table

`table` es lo que devuelve `useReactTable`, `createSolidTable`, `useVueTable` o `createTable` en la v8, o `useTable` en la v9. Para las columnas, la función lee las columnas visibles, fijadas o no (`getLeftVisibleLeafColumns()`, `getCenterVisibleLeafColumns()` y `getRightVisibleLeafColumns()` en la v8, `getStartVisibleLeafColumns()` y `getEndVisibleLeafColumns()` para las fijadas en la v9), o `getVisibleLeafColumns()`, o `getAllLeafColumns()`, según lo que tenga la tabla. Para las filas, lee `getPrePaginationRowModel()` en la v8 o `getPrePaginatedRowModel()` en la v9, `getRowModel()` y, en cada fila, `getValue`, `getLeafRows`, `getIsGrouped` y `getIsSelected`. El ejemplo se ejecuta con un objeto pequeño que tiene los métodos que necesita, en lugar de una tabla:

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

- `rows: 'all'` escribe las filas después de filtrar, agrupar y ordenar, antes de paginar. `'page'` escribe la página actual, y `'selected'` las filas seleccionadas de entre las de `'all'`.
- Una columna sin *accessor*, como una casilla de selección o una columna de acciones, se omite.
- El encabezado es `meta.excelHeader` si es texto; si no, `header` si es texto; si no, `accessorKey`; si no, el `id` de la columna. Un `header` que dibuja marcado no se puede leer, así que dale a esa columna `meta: { excelHeader: 'Título' }`.
- El ancho es `column.getSize()`. TanStack Table da 150 píxeles a cada columna salvo que fijes `size`; usa `autoWidth: true` para ajustar las columnas a su contenido.

## AG Grid

`api` es el `GridApi` que devuelve `createGrid`, o el que te dan `onGridReady` y, en React, `gridRef.current.api`. La función lee `getAllDisplayedColumns()`, `getDisplayNameForColumn(column, null)`, `forEachNodeAfterFilterAndSort()`, `getCellValue({ rowNode, colKey, useFormatter })`, `getSelectedNodes()` y, en cada columna, `getColId()` y `getActualWidth()`. El ejemplo se ejecuta con un objeto pequeño que tiene esos métodos, en lugar de una tabla:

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

- Se omiten la columna de casillas de selección y la de números de fila que añade AG Grid.
- Una fila con `node.group` es una fila de grupo.
- Necesita el *Client-Side Row Model*, el que usa la tabla por defecto. Si registras los módulos de AG Grid uno a uno en lugar de `AllCommunityModule`, registra `ClientSideRowModelApiModule`, `CellApiModule` y `ColumnApiModule`, y `RowSelectionModule` para `selectedOnly`.

## MUI X Data Grid

`apiRef` es la referencia de `useGridApiRef()` que pasas a `<DataGrid apiRef={apiRef} />`. Llama a la función cuando la tabla ya se ha dibujado, por ejemplo en un manejador de clic; antes, `apiRef.current` es `null` y la función lanza un `ExcelBridgeError` con el código `INVALID_INPUT`. Lee `getVisibleColumns()`, `getSortedRowIds()`, `state.filter.filteredRowsLookup`, `getRowNode(id)`, `getRow(id)`, `getRowValue(row, column)`, `getRowFormattedValue(row, column)` y `getSelectedRows()`. El ejemplo se ejecuta con un objeto pequeño que tiene esos métodos, en lugar de una tabla:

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

- Se omiten la columna de casillas de selección, las columnas `actions` y las que tienen `disableExport: true`, como en la exportación a CSV de la propia tabla.
- El encabezado es `headerName`, o `field` si no lo tiene.
- Las columnas van en el orden de `getVisibleColumns()`, como en la exportación a CSV de la tabla, así que una columna fijada con el plan Pro conserva su lugar en ese orden.
- Se omite una fila cuyo nodo no es de `type` `'leaf'`, salvo que sea una fila `'group'` y actives `groupRows`.

## Descarga el archivo

En el navegador, pasa la hoja a `createWorkbook` y el `Blob` a `downloadXlsx`. Créalo en el manejador de clic, para que la exportación lea la tabla tal como está en ese momento:

```ts title="export-button.ts" run=false
import { ExcelWriter, agGridToSheet, downloadXlsx } from 'excel-bridge';
import type { AgGridApiLike } from 'excel-bridge';

export function exportOrders(api: AgGridApiLike) {
  const sheet = agGridToSheet(api, { name: 'Orders', selectedOnly: api.getSelectedNodes().length > 0 });
  downloadXlsx(new ExcelWriter().createWorkbook([sheet]), 'orders');
}
```
