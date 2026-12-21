---
title: Migrate from SheetJS
description: What to do when npm audit flags xlsx 0.18.5, the excel-bridge/sheetjs compatibility layer and its codemod, how SheetJS (xlsx) calls map to excel-bridge task by task, and which SheetJS features have no equivalent.
group: Migrate
groupOrder: 4
order: 2
---

# Migrate from SheetJS

SheetJS converts between many file formats through one worksheet object, with cells addressed as `ws["A1"]` and sheet settings in keys such as `"!merges"` and `"!cols"`. excel-bridge handles `.xlsx`, plus legacy `.xls` and CSV through separate functions, and describes each sheet as plain data: rows of values, styles keyed by `"<row>-<col>"` and a few sibling fields.

To keep your SheetJS code, change its import to `excel-bridge/sheetjs`: see [Change the import, keep the code](#change-the-import-keep-the-code). To move to the excel-bridge API, follow [Task by task](#task-by-task).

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

## Change the import, keep the code

`excel-bridge/sheetjs` implements the SheetJS Community Edition API on top of excel-bridge: the same `{ SheetNames, Sheets }` workbook object, cells keyed by A1 address (`{ t, v, w, f, z }`), the `!ref`, `!merges`, `!cols`, `!rows` and `!autofilter` keys, and the same function names. Point the import at it and code that reads and writes `.xlsx`, `.xls` and CSV keeps working:

```ts title="report.ts"
import * as XLSX from 'excel-bridge/sheetjs';

const workbook = XLSX.readFile('sales.xlsx');
const rows = XLSX.utils.sheet_to_json<{ Name: string; Qty: number }>(
  workbook.Sheets[workbook.SheetNames[0]]
);

const copy = XLSX.utils.json_to_sheet(rows);
copy['!cols'] = [{ wch: 20 }, { wch: 10 }];
XLSX.utils.book_append_sheet(workbook, copy, 'Copy');
XLSX.writeFile(workbook, 'sales-copy.xlsx');
```

The default export, `require('excel-bridge/sheetjs')` and the TypeScript types (`WorkBook`, `WorkSheet`, `CellObject`, `Range` and the option types) work as they do with `xlsx`. The layer covers:

- **Reading.** `read(data, opts)` reads `.xlsx`, Excel 97-2003 `.xls` and CSV, with `type` set to `'array'`, `'buffer'`, `'base64'`, `'binary'`, `'string'` (CSV text) or `'file'`, and the options `cellDates`, `cellFormula`, `cellText`, `cellHTML`, `cellNF`, `cellStyles` (for `!cols` and `!rows`), `sheetStubs`, `sheetRows`, `sheets`, `bookSheets`, `bookProps`, `dateNF`, `raw` and `xlfn`. `readFile(path)` reads a file in Node.js.
- **Writing.** `write(wb, opts)` and `writeFile(wb, filename, opts)` take `bookType` `'xlsx'`, `'xls'`, `'biff8'` or `'csv'`, and `write` returns the `type` you ask for: `'array'`, `'buffer'`, `'base64'`, `'binary'` or, for CSV, `'string'`. `writeFile` writes the file in Node.js and downloads it in the browser. `writeFileXLSX` and `writeXLSX` work too. Values, formulas, number formats (`z`), merges, column widths, row heights, hidden rows, columns and sheets, outline levels, autofilters, hyperlinks (`l`), defined names, page margins and the title, author and subject are written.
- **`utils`.** `aoa_to_sheet`, `json_to_sheet`, `sheet_add_aoa`, `sheet_add_json`, `sheet_to_json`, `sheet_to_csv`, `sheet_to_txt`, `sheet_to_html`, `sheet_to_formulae`, `table_to_sheet`, `table_to_book`, `book_new`, `book_append_sheet`, `book_set_sheet_visibility`, `encode_cell`, `decode_cell`, `encode_range`, `decode_range`, `encode_col`, `decode_col`, `encode_row`, `decode_row`, `format_cell`, `sheet_get_cell`, the `cell_set_*` helpers and `consts`, with the same options as SheetJS.
- **`SSF`.** `SSF.format`, `SSF.is_date` and `SSF.parse_date_code`. Formatted text, in `w` and in `SSF.format`, comes from [`formatCellValue`](../../api/#import-and-export).

The test suite runs these functions next to SheetJS 0.20.3 (`@e965/xlsx`) on the files in `tests/fixtures` and on generated workbooks, and compares the cells and the output of `sheet_to_json`, `sheet_to_csv` and `sheet_to_html`. It also reads the files the layer writes with SheetJS and compares them with the files SheetJS writes from the same workbook object.

The layer is built for compatibility, not size: `utils` and the default export are single objects, so a bundler keeps all of them. To ship only the part you use, or to add styles, freeze panes and data validation, move to the excel-bridge API on the rest of this page.

## Rewrite the imports with the codemod

The `excel-bridge` command finds the SheetJS imports in your code. Without `--write` it only reports:

```bash
npx excel-bridge migrate-sheetjs src
```

```text
src/export.ts
  1: 'xlsx' -> 'excel-bridge/sheetjs'
  24: warning: cell styles (.s) are ignored: style cells with ExcelWriter from excel-bridge

1 file, 1 import, 1 warning.
Dry run: no file was changed. Run again with --write to rewrite the imports.
```

With `--write` it rewrites the imports of `xlsx`, `xlsx/xlsx.mjs`, `@e965/xlsx` and the SheetJS CDN build to `excel-bridge/sheetjs`:

```bash
npx excel-bridge migrate-sheetjs src --write
```

Paths default to the current directory, and `node_modules`, `dist`, `build`, `coverage`, `out` and hidden directories are skipped. In files that import SheetJS it warns about the APIs the layer does not cover: `XLSX.stream`, cell styles in `.s`, `cellStyles`, a `bookType` other than `xlsx`, `xls`, `biff8` or `csv`, `.xlsb` and `.ods` file names, `CFB`, `writeFileAsync`, dense sheets, comments, passwords, codepages, `SSF.load`, `sheet_add_dom`, VBA, `!protect` and array formulas. Then install excel-bridge, deal with each warning, run your tests and remove `xlsx`.

## What the compatibility layer does not cover

- **Other file formats.** It reads `.xlsx`, CSV and Excel 97-2003 `.xls`, and writes `.xlsx`, `.xls` and CSV. An `.xls` is read with [`parseXls`](../../guide/reading/#read-a-legacy-xls-file), so it gives values, formulas (`f`), dates and layout but no styles beyond number formats. `bookType: 'xls'` or `'biff8'`, or a file name ending in `.xls`, writes with [`createXlsBuffer`](../../guide/import-export/#write-a-legacy-xls-file): values, formulas, number formats, merges, column widths, row heights, hidden rows, columns and sheets, outline levels and defined names, but not autofilters, hyperlinks, page margins or the title, author and subject. A formula with a function newer than Excel 2003 is written as its cached value. An encrypted file or an Excel 5.0/95 `.xls` throws an `ExcelBridgeError` with code `UNSUPPORTED`. `.xlsb` is not read or written by the layer: use [`parseXlsb`](../../guide/reading/#read-an-xlsb-file) and [`createXlsbBuffer`](../../guide/import-export/#write-an-xlsb-file) from the package root. ODS, Numbers, HTML and XML spreadsheets are not read or written by the layer; the package root reads and writes ODS with [`parseOds` and `createOdsBuffer`](../../guide/import-export/#read-and-write-opendocument-ods).
- **Missing functions.** `XLSX.stream`, `writeFileAsync`, `sheet_add_dom`, `CFB`, `SSF.load` and the SSF format table are not there.
- **Styles and other cell extras.** Cell styles in `.s`, a SheetJS Pro feature, are ignored on write and not read. Comments (`.c`) are not written. An array formula (`F`) is written as a plain formula in its first cell. Sheet protection (`!protect`), VBA macros and passwords are not supported.
- **Dense sheets.** `dense: true` and `!data` are not supported: sheets are always objects keyed by A1 address.
- **Reading.** `!ref` is the range of the cells the reader returns, not the file's `<dimension>`. `sheetStubs` adds stubs only for empty cells that have a style or a formula, or that end a row. Rich text is read as plain text, so `h` holds the escaped text. In a 1904 workbook, date serials in `v` count from 1904 and `Workbook.WBProps.date1904` is `true`, as in SheetJS.
- **Writing.** Hyperlinks other than `http`, `https`, `mailto` and places in the workbook are dropped. Column widths are capped at 255 characters and row heights at 409.5 points. The file has no `<dimension>`, so a reader sees the range of the cells, not `!ref`.
- **CSV.** Bytes are read as UTF-8, or UTF-16 with a byte order mark, where SheetJS reads them as Latin-1. `dateNF` does not change which text is read as a date, and `codepage` is ignored.
- **Errors.** Errors are `ExcelBridgeError`s with a `code`. Check them with `isExcelBridgeError`.
- **Number formats.** `formatCellValue` follows Excel where SSF does not: halves round away from zero (`-1234.5` with `0` shows `-1235`), a negative value that rounds to zero keeps its sign (`-0.00`), `[$-409]` adds no currency symbol, extra digits go into the first placeholder (`000-00-0000`), `00.00E+00` keeps two integer digits, `am/pm` keeps its case, `*` fill characters are dropped and a time that rounds up to midnight shows `AM`.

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

- The styles and formula text of an `.xlsb`, the styles of an `.xls` you read, formulas in an `.xlsb` you write, and the `.xls` parts the writer leaves out (validation, conditional formats, hyperlinks, images and notes). excel-bridge reads and writes `.xlsx`, `.xlsb` (with [`parseXlsb`](../../guide/reading/#read-an-xlsb-file) and [`createXlsbBuffer`](../../guide/import-export/#write-an-xlsb-file)) and OpenDocument `.ods` (with [`parseOds` and `createOdsBuffer`](../../guide/import-export/#read-and-write-opendocument-ods)), reads the values, formulas and layout of an Excel 97-2003 `.xls` with [`parseXls`](../../guide/reading/#read-a-legacy-xls-file), writes an `.xls` with [`createXlsBuffer`](../../guide/import-export/#write-a-legacy-xls-file), and converts CSV with [`sheetToCsv` and `csvToRows`](../../guide/import-export/).
- Creating pivot tables with filter selections, calculated fields or grouping, and charts beyond the seven common types. Charts ([`chart()`](../../guide/charts/), read with `readCharts()`), images ([`image()`](../../guide/images/), read with `readImages()`), print setup ([`pageSetup()`](../../guide/layout/#printing)), notes, Excel tables and sheet protection ([`note()`, `table()` and `sheetProtection()`](../../guide/notes-tables/)), pivot tables over a range and threaded comments ([`pivotTable()` and `threadedComment()`](../../guide/pivots-comments/)), rich text and diagonal borders ([Style cells](../../guide/styling/)) are supported.
- Editing a file beyond cell values while keeping everything else. [`fillTemplate` and `patchWorkbook`](../../guide/templates/) keep the other parts, change cell values and repeat template rows; `Workbook` can edit more and, with its [optional parts](../../guide/workbook/#optional-parts), keeps charts, pivot tables, threaded comments and most of what it does not model.
- Reading a very large file with its styles. [`streamSheetRows`](../../guide/reading/#read-a-large-file-row-by-row) reads values row by row from bytes, a `Blob` or a one-way stream such as `fs.createReadStream`.

## Why switch

- **Size.** Writing a file with `ExcelWriter` adds 16.7 KB min+gzip to a browser bundle, against 95.8 KB for SheetJS `utils` + `write` from npm `xlsx@0.18.5`. Reading with `ExcelReader` adds 14.4 KB. Newer SheetJS builds from its CDN were not measured. See [Performance and size](../../performance/).
- **Styling, freeze panes, conditional formatting and a streaming writer** in the MIT-licensed package.
- **One runtime dependency**, `fflate`, against 7 declared by `xlsx@0.18.5`.
- **Signed releases on npm.** Releases from 1.2.0 on are published with provenance. `xlsx@0.18.5`, the last version on npm, has known security advisories.
- **A synchronous API** for bytes you already have, and the same calls in the browser, Node.js, Bun and Deno. The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. CI also runs a browser smoke test in headless Chromium.
