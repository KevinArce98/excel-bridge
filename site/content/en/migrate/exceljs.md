---
title: Migrate from ExcelJS
description: Map ExcelJS calls to excel-bridge, task by task, and see which ExcelJS features have no equivalent.
group: Migrate
groupOrder: 4
order: 1
---

# Migrate from ExcelJS

ExcelJS builds a workbook by mutating cells one at a time. excel-bridge describes each sheet as plain data: rows of values, styles keyed by `"<row>-<col>"` and a few sibling fields. Most exports become shorter, and the parts ExcelJS does that excel-bridge does not are listed below, so you can decide before you start.

The ExcelJS calls on this page come from the [ExcelJS README](https://github.com/exceljs/exceljs#readme).

## Install

```bash tab="npm"
npm install excel-bridge
```

```bash tab="pnpm"
pnpm add excel-bridge
```

Keep `exceljs` installed until nothing imports it, then remove it.

## Task by task

| Task | ExcelJS | excel-bridge |
| --- | --- | --- |
| Create a workbook | `new ExcelJS.Workbook()` | `new ExcelWriter()` for a one-shot export, or `Workbook.create()` to build step by step |
| Add a sheet | `workbook.addWorksheet('Sales')` | One `{ data, options: { name: 'Sales' } }` per sheet, or `wb.addSheet('Sales', rows)` |
| Set values | `worksheet.getCell('B5').value = 'Hello'`, `worksheet.addRow([3, 'Sam', new Date()])` | Rows in `data`, or `wb.setCellValue('Sales', 4, 1, 'Hello')` with zero-based indexes |
| Font | `cell.font = { name, size, bold, underline }` | `{ fontName, fontSize, bold, italic, underline, color }` in `styles` |
| Fill | `cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb } }` | `{ background: '#F08080' }` |
| Borders | `cell.border = { top: { style: 'thin' }, … }` | `{ border: 'thin' }` or `{ border: { top: 'thin', bottom: { style: 'double', color: '#CC0000' } } }` |
| Number formats | `cell.numFmt = '0.00%'` | `{ numberFormat: '0.00%' }` |
| Merge | `worksheet.mergeCells('A4:B5')` | `mergeCells: ['A4:B5']` |
| Column widths | `{ header, key, width }` in `columns`, or `worksheet.getColumn(3).width = 15` | `options.columnWidths: [10, 24, 15]`, or `autoWidth: true` |
| Freeze panes | `worksheet.views = [{ state: 'frozen', xSplit: 2, ySplit: 3 }]` | `options.freezePane: { row: 3, col: 2 }` |
| Data validation | `cell.dataValidation = { type: 'list', formulae: ['"One,Two"'] }` | `validations: [dataValidation.list('A2:A100', ['One', 'Two'])]` |
| Conditional formatting | `worksheet.addConditionalFormatting({ ref, rules })` | `conditionalFormats: [{ type: 'expression', range, formula, style }]` |
| Hyperlinks | `cell.value = { text, hyperlink }` | Text in `data`, plus `hyperlinks: [hyperlink.url('A2', 'https://…')]` |
| Formulas | `{ formula: 'A1+A2', result: 7 }` | The same shape: `{ formula: 'A1+A2', result: 7 }` |
| Read a file | `await workbook.xlsx.load(data)`, `await workbook.xlsx.readFile(filename)` | `new ExcelReader().parseFromBuffer(bytes)`, synchronous; `await reader.parseFromFile(file)` in the browser |
| Stream large exports | `new ExcelJS.stream.xlsx.WorkbookWriter({ filename })`, `row.commit()`, `await workbook.commit()` | `createExcelWorkbookStream([{ name, rows }])`, rows from any iterable |
| Read large files row by row | `new ExcelJS.stream.xlsx.WorkbookReader(filename)`, then `for await` over its worksheets and rows | `for await (const row of streamSheetRows(blob, { sheet }))`. See [Read a large file row by row](../../guide/reading/#read-a-large-file-row-by-row) |
| Download in the browser | `await workbook.xlsx.writeBuffer()`, then your own `Blob` and link | `downloadXlsx(new ExcelWriter().createWorkbook(sheets), 'report')` |
| Send from a server | `await workbook.xlsx.writeBuffer()` | `createWorkbookBuffer(sheets)` returns a `Uint8Array`; `xlsxResponse(body, 'report')` returns a `Response` |

Indexes differ: ExcelJS rows and columns start at 1, and excel-bridge indexes start at 0. Ranges such as `'A4:B5'` are the same in both.

## The same report, both ways

ExcelJS, from its documented calls:

```js title="exceljs.js"
const ExcelJS = require('exceljs');

const workbook = new ExcelJS.Workbook();
const worksheet = workbook.addWorksheet('Sales');
worksheet.addRow(['Product', 'Price', 'Qty', 'Total']);
worksheet.addRow(['Laptop', 999.99, 5, { formula: 'B2*C2', result: 4999.95 }]);
worksheet.getRow(1).font = { bold: true };
worksheet.getCell('B2').numFmt = '#,##0.00';
worksheet.views = [{ state: 'frozen', ySplit: 1 }];
await workbook.xlsx.writeFile('sales.xlsx');
```

excel-bridge:

```ts title="excel-bridge.ts"
import fs from 'node:fs';
import { ExcelWriter } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const bold = { bold: true };

const sales: ExcelData = {
  data: [
    ['Product', 'Price', 'Qty', 'Total'],
    ['Laptop', 999.99, 5, { formula: 'B2*C2', result: 4999.95 }],
  ],
  styles: { '0-0': bold, '0-1': bold, '0-2': bold, '0-3': bold, '1-1': { numberFormat: '#,##0.00' } },
  options: { name: 'Sales', freezePane: { row: 1 } },
};

fs.writeFileSync('sales.xlsx', new ExcelWriter().createWorkbookBuffer([sales]));
```

There is no row-level style: give each cell its style, which is easy to build from the data. See [Style cells](../../guide/styling/).

## Things that work differently

- **Writing is synchronous.** `createWorkbookBuffer` and `createWorkbook` return the bytes or the `Blob` directly. Only the streaming writer and `parseFromFile` are asynchronous.
- **Colours are hex strings.** `'#4472C4'`, `'4472C4'` or `'#FF4472C4'`, not `{ argb }`. A name such as `red` throws.
- **A string is always text.** A plain string that starts with `=` is written as text. Write formulas as `{ formula }`, the same shape ExcelJS uses. See [Write values and formulas](../../guide/values/).
- **The writers return a plain `Uint8Array`, not a `Buffer`.** Express 4 needs `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`.
- **Read cells carry a `type`.** Check `cell.type` and TypeScript narrows `cell.value`. See [Read a workbook](../../guide/reading/).

## What excel-bridge does not do

Stay on ExcelJS if you depend on any of these. The full list is in [Limits and alternatives](../../limitations/).

- Creating charts, comments, Excel tables, pivot tables, rich text and diagonal borders. Images ([`image()`](../../guide/images/)) and print setup ([`pageSetup()`](../../guide/layout/#printing)) are supported.
- Editing a file beyond cell values while keeping everything else. [`fillTemplate` and `patchWorkbook`](../../guide/templates/) keep charts and macros but only change cell values; `Workbook` can edit more but drops what it does not model.
- Reading a very large file from a one-way stream, or with its styles. [`streamSheetRows`](../../guide/reading/#read-a-large-file-row-by-row) reads values row by row from bytes or a `Blob`.
- Filter criteria and sort state, and the input and error messages of a data validation rule.
- The streaming writer does not support `validations`, `conditionalFormats` or a sheet `state`.

## Why switch

- **Size.** Writing a file with `ExcelWriter` adds 14.6 KB min+gzip to a browser bundle, against 272.1 KB for ExcelJS's default browser build, which is not tree-shakeable. Reading with `ExcelReader` adds 11.9 KB. See [Performance and size](../../performance/) for the method.
- **One runtime dependency**, `fflate`, against 9 declared by `exceljs@4.4.0`.
- **Tree-shakeable ESM and CommonJS builds**, with types for every export.
- **Signed releases.** Releases from 1.2.0 on are published to npm with provenance.
- **A synchronous API** for bytes you already have, and the same calls in the browser, Node.js, Bun and Deno. The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. CI also runs a browser smoke test in headless Chromium.
