---
title: Migrate from write-excel-file
description: Map write-excel-file calls to excel-bridge, task by task, and see where each library fits better.
group: Migrate
groupOrder: 4
order: 3
---

# Migrate from write-excel-file

write-excel-file writes a sheet from rows of cells, where a cell can be an object that carries its own style. excel-bridge also takes rows of values, but keeps styles next to the data, keyed by `"<row>-<col>"`, and reads files as well as writing them.

The write-excel-file calls on this page come from the [write-excel-file README](https://github.com/catamphetamine/write-excel-file#readme) and use the 4.x API.

## Install

```bash tab="npm"
npm install excel-bridge
```

```bash tab="pnpm"
pnpm add excel-bridge
```

If you read files with read-excel-file, excel-bridge can replace both. Keep each package installed until nothing imports it.

## Task by task

| Task | write-excel-file | excel-bridge |
| --- | --- | --- |
| Import | `write-excel-file/node`, `write-excel-file/browser` or `write-excel-file/universal` | One entry, `excel-bridge`, for the browser and Node.js |
| Create a workbook | `writeExcelFile(sheetData)` | `new ExcelWriter().createWorkbookBuffer(sheets)` |
| Several sheets | `writeExcelFile([{ data, sheet: 'Sheet 1' }, …])` | `[{ data, options: { name: 'Sheet 1' } }, …]` |
| Set values | Rows of values or `{ value, type }` cells | Rows of values in `data` |
| Rows from objects | `writeExcelFile(objects, { columns })` with `header` and `cell(object)` per column | `objectsToSheet(objects, columns)` with `key` and `header` per column |
| Fonts and fills | `{ value, fontWeight: 'bold', textColor, backgroundColor }` | `{ bold: true, color, background }` in `styles` |
| Borders | `{ borderStyle, borderColor }` | `{ border: { style: 'thin', color: '#CCCCCC' } }`, or one entry per side |
| Number formats | `{ value, format: '#,##0.00' }`, and `dateFormat` for dates | `{ numberFormat: '#,##0.00' }` |
| Alignment and wrapping | `{ align: 'center', wrap: true }` | `{ align: 'center', wrapText: true }` |
| Merge | `{ value, columnSpan: 2, rowSpan: 2 }` | `mergeCells: ['A1:B2']` |
| Column widths | `{ columns: [{ width: 20 }] }` | `options.columnWidths: [20]`, or `autoWidth: true` |
| Freeze panes | `stickyRowsCount: 1`, `stickyColumnsCount: 1` | `options.freezePane: { row: 1, col: 1 }` |
| Data validation | A third-party feature package | `validations: [dataValidation.list('A2:A100', ['Open', 'Done'])]` |
| Conditional formatting | The `conditionalFormatting` option | `conditionalFormats: [{ type: 'cellValue', range, operator, value, style }]` |
| Hyperlinks | Not covered in its README | `hyperlinks: [hyperlink.url('A2', 'https://…')]` |
| Formulas | `{ type: 'Formula', value: '=AVERAGE(A1:A10)' }` | `{ formula: 'AVERAGE(A1:A10)' }` |
| Read a file | read-excel-file, a separate package | `new ExcelReader().parseFromBuffer(bytes)`; `await reader.parseFromFile(file)` in the browser |
| Stream large exports | `await writeExcelFile(sheetData).toStream()` | `createExcelWorkbookStream([{ name, rows }])`, rows from any iterable |
| Download in the browser | `await writeExcelFile(sheetData).toFile('file.xlsx')` from `write-excel-file/browser` | `downloadXlsx(new ExcelWriter().createWorkbook(sheets), 'file')` |
| Send from a server | `await writeExcelFile(sheetData).toBuffer()` | `createWorkbookBuffer(sheets)` returns a `Uint8Array`; `xlsxResponse(body, 'report')` returns a `Response` |

## The same export, both ways

write-excel-file, from its documented calls:

```js title="write-excel-file.js"
import writeExcelFile from 'write-excel-file/node';

const sheetData = [
  [{ value: 'Product', fontWeight: 'bold' }, { value: 'Price', fontWeight: 'bold' }],
  ['Laptop', { value: 999.99, format: '#,##0.00' }],
];

await writeExcelFile(sheetData, { columns: [{ width: 20 }, { width: 10 }], stickyRowsCount: 1 }).toFile('sales.xlsx');
```

excel-bridge:

```ts title="excel-bridge.ts"
import fs from 'node:fs';
import { ExcelWriter } from 'excel-bridge';

const bold = { bold: true };

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Product', 'Price'],
      ['Laptop', 999.99],
    ],
    styles: { '0-0': bold, '0-1': bold, '1-1': { numberFormat: '#,##0.00' } },
    options: { name: 'Sales', columnWidths: [20, 10], freezePane: { row: 1 } },
  },
]);

fs.writeFileSync('sales.xlsx', bytes);
```

## Things that work differently

- **Writing is synchronous.** `createWorkbookBuffer` and `createWorkbook` return the bytes or the `Blob` directly, with no `await`.
- **Styles sit beside the data.** A cell in `data` is only a value, and its style lives in `styles` under `"<row>-<col>"` with zero-based indexes. See [Style cells](../../guide/styling/).
- **Dates need no format.** A `Date` cell gets the built-in short date format unless its style has a date `numberFormat`.
- **The writers return a plain `Uint8Array`, not a `Buffer`.** Express 4 needs `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`.

## What excel-bridge does not do

The full list is in [Limits and alternatives](../../limitations/). Stay on write-excel-file, or pick another library, if you depend on any of these:

- Creating pivot tables with filter selections, calculated fields or grouping, and charts beyond the seven common types. Charts ([`chart()`](../../guide/charts/)), images ([`image()`](../../guide/images/)), print setup ([`pageSetup()`](../../guide/layout/#printing)), notes, Excel tables and sheet protection ([`note()`, `table()` and `sheetProtection()`](../../guide/notes-tables/)), pivot tables over a range and threaded comments ([`pivotTable()` and `threadedComment()`](../../guide/pivots-comments/)), rich text and diagonal borders ([Style cells](../../guide/styling/)) are supported. To patch the generated XML for anything else, use the writer's [`transform`](../../guide/notes-tables/#change-the-package-before-it-is-zipped) option.
- Writing the legacy `.xls` format, or formulas in an `.xlsb`: [`createXlsbBuffer`](../../guide/import-export/#write-an-xlsb-file) writes an `.xlsb` with values, layout and cell styles, and stores each formula as its cached result, and [`createOdsBuffer`](../../guide/import-export/#read-and-write-opendocument-ods) writes OpenDocument `.ods`. CSV is covered by [`sheetToCsv` and `csvToRows`](../../guide/import-export/), and schema-validated imports by `readSheetWithSchema`.

## Why switch

- **Reading and writing in one package.** `ExcelReader` reads typed cells, styles, merges and layout, and `Workbook` loads a file, edits it and saves it.
- **Size.** Writing with `ExcelWriter` adds 16.7 KB min+gzip to a browser bundle, against 19.8 KB for `write-excel-file/universal`. Reading with `ExcelReader` adds 14.4 KB. See [Performance and size](../../performance/).
- **Data validation, hyperlinks, autofilters and a streaming writer** that takes rows from any sync or async iterable.
- **One runtime dependency**, `fflate`, and tree-shakeable ESM and CommonJS builds with types for every export.
- **Signed releases.** Releases from 1.2.0 on are published to npm with provenance.
- **The same calls in the browser, Node.js, Bun and Deno.** The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. CI also runs a browser smoke test in headless Chromium.
