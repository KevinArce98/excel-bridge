---
title: Migrate from SheetJS
description: What to do when npm audit flags xlsx 0.18.5, how SheetJS (xlsx) calls map to excel-bridge task by task, and which SheetJS features have no equivalent.
group: Migrate
groupOrder: 4
order: 2
---

# Migrate from SheetJS

SheetJS converts between many file formats through one worksheet object, with cells addressed as `ws["A1"]` and sheet settings in keys such as `"!merges"` and `"!cols"`. excel-bridge handles `.xlsx` only, and describes each sheet as plain data: rows of values, styles keyed by `"<row>-<col>"` and a few sibling fields.

The SheetJS calls on this page come from the [SheetJS documentation](https://docs.sheetjs.com/) and apply to the Community Edition.

## If `npm audit` flags `xlsx`

`npm audit` reports two high-severity advisories for `xlsx@0.18.5`, the last version on npm (checked 2026-12-17):

| Advisory | Issue | Fixed in |
| --- | --- | --- |
| [GHSA-4r6h-8v6p-xvw6](https://github.com/advisories/GHSA-4r6h-8v6p-xvw6) (CVE-2023-30533) | Prototype pollution when reading a crafted file | 0.19.3 |
| [GHSA-5pgg-2g8v-p4x9](https://github.com/advisories/GHSA-5pgg-2g8v-p4x9) (CVE-2024-22363) | Regular expression denial of service (ReDoS) | 0.20.2 |

Neither fixed version is on npm. SheetJS publishes them on [its own CDN](https://cdn.sheetjs.com/).

- **Who is affected.** The prototype pollution advisory affects reading files and says that workflows which only export data are not affected. The ReDoS advisory does not say which calls are affected.
- **To stay on SheetJS,** install the Community Edition from its CDN. The latest version there is 0.20.3: `npm install https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`. A tarball URL is not updated by `npm update` or Dependabot, so watch the SheetJS site for new versions.
- **To switch to excel-bridge,** the rest of this page maps each SheetJS call. excel-bridge is published to npm with provenance and has one runtime dependency. Its reader has [limits](../../guide/errors/) for files you did not make, but it is not hardened for untrusted files beyond them. See [Security](../../security/).

## Install

```bash tab="npm"
npm install excel-bridge
```

```bash tab="pnpm"
pnpm add excel-bridge
```

The `xlsx` package on npm stops at 0.18.5. SheetJS publishes newer Community Edition builds on its own CDN. Keep whichever you use installed until nothing imports it.

## Task by task

| Task | SheetJS | excel-bridge |
| --- | --- | --- |
| Create a workbook | `XLSX.utils.book_new()` | `new ExcelWriter()` for a one-shot export, or `Workbook.create()` to build step by step |
| Add a sheet | `XLSX.utils.book_append_sheet(workbook, worksheet, 'Sales')` | One `{ data, options: { name: 'Sales' } }` per sheet, or `wb.addSheet('Sales', rows)` |
| Set values | `XLSX.utils.aoa_to_sheet(rows)`, `XLSX.utils.json_to_sheet(objects)` | Rows in `data`, or `objectsToSheet(objects, columns)` |
| Fonts, fills and borders | Not in the Community Edition; SheetJS Pro offers cell styling | `{ bold, fontName, fontSize, color, background, border }` in `styles` |
| Number formats | `worksheet['B2'].z = '0.00%'` | `{ numberFormat: '0.00%' }` |
| Merge | `worksheet['!merges'] = [XLSX.utils.decode_range('A1:B2')]` | `mergeCells: ['A1:B2']` |
| Column widths | `worksheet['!cols'] = [{ wch: 10 }]` | `options.columnWidths: [10]`, or `autoWidth: true` |
| Freeze panes | Not in the Community Edition; SheetJS Pro offers frozen rows | `options.freezePane: { row: 1 }` |
| Data validation | No Community Edition API in the documentation | `validations: [dataValidation.list('A2:A100', ['Open', 'Done'])]` |
| Conditional formatting | SheetJS Pro | `conditionalFormats: [{ type: 'cellValue', range, operator, value, style }]` |
| Hyperlinks | `worksheet['A1'].l = { Target, Tooltip }` | Text in `data`, plus `hyperlinks: [hyperlink.url('A1', 'https://…', { tooltip })]` |
| Formulas | `{ t: 'n', v: 3, f: 'A1+A2' }` | `{ formula: 'A1+A2', result: 3 }` |
| Read a file | `XLSX.read(data, opts)`, `XLSX.readFile(filename, opts)` | `new ExcelReader().parseFromBuffer(bytes)`; `await reader.parseFromFile(file)` in the browser |
| Rows as objects | `XLSX.utils.sheet_to_json(worksheet)` | `sheetToObjects(sheet)` |
| Stream large exports | SheetJS Pro | `createExcelWorkbookStream([{ name, rows }])` |
| Download in the browser | `XLSX.writeFile(workbook, 'report.xlsx')` | `downloadXlsx(new ExcelWriter().createWorkbook(sheets), 'report')` |
| Send from a server | `XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' })` | `createWorkbookBuffer(sheets)` returns a `Uint8Array`; `xlsxResponse(body, 'report')` returns a `Response` |

Both libraries leave out the leading `=` of a formula and neither calculates formulas. A formula written without a value is calculated when Excel opens the file.

## The same export, both ways

SheetJS, from its documented calls:

```js title="sheetjs.js"
const XLSX = require('xlsx');

const worksheet = XLSX.utils.aoa_to_sheet([
  ['Product', 'Price'],
  ['Laptop', 999.99],
]);
worksheet['!cols'] = [{ wch: 20 }, { wch: 10 }];
worksheet['B2'].z = '#,##0.00';

const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, worksheet, 'Sales');
XLSX.writeFile(workbook, 'sales.xlsx');
```

excel-bridge:

```ts title="excel-bridge.ts"
import fs from 'node:fs';
import { ExcelWriter } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Product', 'Price'],
      ['Laptop', 999.99],
    ],
    styles: { '1-1': { numberFormat: '#,##0.00' } },
    options: { name: 'Sales', columnWidths: [20, 10] },
  },
]);

fs.writeFileSync('sales.xlsx', bytes);
```

## Things that work differently

- **Read cells are typed.** Each cell has a `type` (`'string'`, `'number'`, `'boolean'`, `'date'`, `'error'` or `'empty'`), and dates come back as `Date`. See [Read a workbook](../../guide/reading/).
- **Rows are indexed by position.** `sheet.data[4]` is row 5, and rows missing from the file are holes in the array.
- **Strings are always text.** A string that starts with `=` is written as text; only `{ formula }` writes a formula. See [Write values and formulas](../../guide/values/).
- **The writers return a plain `Uint8Array`, not a `Buffer`.** Express 4 needs `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`.

## What excel-bridge does not do

Stay on SheetJS if you depend on any of these. The full list is in [Limits and alternatives](../../limitations/).

- ODS and the legacy `.xls` and `.xlsb` formats. excel-bridge reads and writes `.xlsx`, and converts CSV with [`sheetToCsv` and `csvToRows`](../../guide/import-export/).
- Creating charts, comments, Excel tables, pivot tables and rich text. Images ([`image()`](../../guide/images/)) and print setup ([`pageSetup()`](../../guide/layout/#printing)) are supported.
- Editing a file beyond cell values while keeping everything else. [`fillTemplate` and `patchWorkbook`](../../guide/templates/) keep the other parts but only change cell values; `Workbook` can edit more but drops what it does not model.
- Reading a very large file from a one-way stream, or with its styles. [`streamSheetRows`](../../guide/reading/#read-a-large-file-row-by-row) reads values row by row from bytes or a `Blob`.

## Why switch

- **Size.** Writing a file with `ExcelWriter` adds 14.6 KB min+gzip to a browser bundle, against 95.8 KB for SheetJS `utils` + `write` from npm `xlsx@0.18.5`. Reading with `ExcelReader` adds 11.9 KB. Newer SheetJS builds from its CDN were not measured. See [Performance and size](../../performance/).
- **Styling, freeze panes, conditional formatting and a streaming writer** in the MIT-licensed package.
- **One runtime dependency**, `fflate`, against 7 declared by `xlsx@0.18.5`.
- **Signed releases on npm.** Releases from 1.2.0 on are published with provenance. `xlsx@0.18.5`, the last version on npm, has known security advisories.
- **A synchronous API** for bytes you already have, and the same calls in the browser, Node.js, Bun and Deno. The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. CI also runs a browser smoke test in headless Chromium.
