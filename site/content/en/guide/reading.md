---
title: Read a workbook
description: Parse an .xlsx or a legacy .xls from a Buffer or a File into typed cells, styles and layout, and handle rows that are missing.
group: Guide
groupOrder: 2
order: 5
---

# Read a workbook

`ExcelReader` turns an `.xlsx` into plain objects: every sheet with its typed cells, its styles and its layout. Reading is synchronous for bytes you already have, and asynchronous for a browser `File`.

```ts title="read.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const reader = new ExcelReader();

const workbook = reader.parseFromBuffer(fs.readFileSync('data.xlsx'));

const [sheet] = workbook.sheets;
console.log(sheet.name, sheet.data.length);
```

In the browser, pass the `File` from an `<input type="file">` to `await reader.parseFromFile(file)`. `ExcelBridge.read(buffer)` and `parseExcel(buffer)` do the same as `parseFromBuffer`.

## Cells are typed by `type`

Each cell is one of six shapes, told apart by `type`. Check `type` and TypeScript narrows `value` for you.

```ts title="narrow.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const workbook = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx'));

workbook.sheets[0].data.forEach(row => {
  row.forEach(cell => {
    switch (cell.type) {
      case 'number':
        console.log(cell.coordinate, cell.value.toFixed(2));
        break;
      case 'date':
        console.log(cell.coordinate, cell.value.toISOString());
        break;
      case 'error':
        console.log(cell.coordinate, 'error', cell.value);
        break;
      case 'empty':
        break;
      default:
        console.log(cell.coordinate, cell.value);
    }
  });
});
```

| `type` | `value` | Notes |
| --- | --- | --- |
| `'string'` | `string` | Escapes such as `_x000D_` are decoded. A `t="d"` cell that is not one of the ISO date forms below is read as its text. Rich text is read as its joined text, with the runs in `richText`. |
| `'number'` | `number` | |
| `'boolean'` | `boolean` | |
| `'date'` | `Date` | A cell whose number format is a date, or a `t="d"` cell written as `YYYY-MM-DD` or `YYYY-MM-DDTHH:MM:SS` with an optional fraction and a trailing `Z`. Local wall-clock time: the `Z` is ignored. A date with an offset such as `+05:30`, or a space instead of `T`, is read as text, as Excel shows it. Both date systems (1900 and 1904) are read. |
| `'error'` | `string` | The error text, such as `#DIV/0!`. |
| `'empty'` | `null` | A cell with a style but no value, or padding for a gap between cells in a row. |

Every cell also has `coordinate` (`"B2"`), `rowIndex` and `columnIndex`, both zero-based. A formula cell carries its formula in `formula`, without the leading `=`, and its cached value in `value`. A formula without a cached value is an `'empty'` cell with a `formula`.

## Rows are indexed by position

`sheet.data` is indexed by the row's position in the sheet, so `sheet.data[4]` is row 5. Rows that are not in the file are holes in the array.

```ts title="holes.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const workbook = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx'));
const { data } = workbook.sheets[0];

data.forEach((row, index) => console.log(index + 1, row.length));

for (const row of data) {
  if (!row) continue;
  console.log(row.map(cell => cell.value).join(' | '));
}
```

> [!NOTE]
> `forEach`, `map` and `Object.values` skip holes. A `for...of` loop visits every index and yields `undefined` for a hole, so guard it. `data.length` is the last row plus one.

## Styles, merges and layout

Besides the cells, a `ParsedSheet` exposes what the file says about the sheet.

```ts title="sheet-details.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const { sheets, metadata } = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx'));
const sheet = sheets[0];

sheet.name;
sheet.state;
sheet.styles;
sheet.mergeCells;
sheet.freezePane;
sheet.columnWidths;
sheet.rowHeights;
sheet.hiddenRows;
sheet.hiddenColumns;
sheet.validations;
sheet.conditionalFormats;
sheet.autoFilter;
sheet.hyperlinks;
sheet.rowOutlineLevels;
sheet.columnOutlineLevels;
sheet.view;
sheet.pageSetup;
sheet.notes;
sheet.tables;
sheet.protection;
metadata.creator;
```

- **`state`** is `'hidden'` or `'veryHidden'` for a hidden sheet, and `undefined` otherwise.
- **`styles`** maps `"row-col"` to a `CellStyle`, the same type the writer takes. In a read style, `border` is `true` for a thin black box on all four sides and otherwise an object with one `{ style, color? }` entry for each side that has a line. Custom and built-in number formats are read as their format code, so Excel's percentage format reads as `'0.00%'`; the built-in short date gives no `numberFormat`, because the cell is a `Date`.
- **Colours** of fonts, fills, borders, conditional formats and tabs are `#RRGGBB` strings. RGB colours are returned as stored. Indexed colours come from Excel's 64-colour palette, or from the file's own palette when it has one. Theme colours come from the file's theme part, `xl/theme/theme1.xml`. A `tint` darkens or lightens the colour with the formula the file format gives, which can differ slightly from what Excel shows. An automatic colour, or a theme colour in a file without a theme part, is left out, and a border line without a colour is black.
- **`images`** appear only when you ask for them with `readImages()`. See [Read images](../images/#read-images).
- **`rowHeights`, `hiddenRows` and `hiddenColumns`** appear only for files that have them.
- **`hyperlinks`** are returned as stored, whatever their scheme. Check `url` before you render it as an `<a href>`.
- **`rowOutlineLevels`, `columnOutlineLevels`, `view` and `pageSetup`** use the same shapes as the writer, described in [Lay out sheets](../layout/), and appear only when the file sets them. Excel's defaults, such as portrait orientation or 100% zoom, are left out.
- **Defined names** are on the workbook: `parseExcel(bytes).definedNames` lists `{ name, refersTo, sheet?, hidden? }`. Print areas and print titles are in each sheet's `pageSetup`.
- **`notes`, `tables` and `protection`** use the shapes described in [Notes, tables and protection](../notes-tables/). They appear only when you pass `readNotes()`, `readTables()` or `readProtection()` and the file has them; see [Read notes, tables and protection](../notes-tables/#read-notes-tables-and-protection). Workbook protection is in `parseExcel(bytes, { protection: readProtection() }).protection`.
- **`date1904`** is `true` on the workbook when the file uses the 1904 date system. Date cells are already converted, so you only need it to turn a raw serial into a date yourself.

## Read a large file row by row

`streamSheetRows` reads one sheet a row at a time. It keeps the shared strings and the current row in memory, not the sheet's whole XML or a `ParsedSheet`, so a sheet of a million rows reads in a steady amount of memory.

```ts title="stream-rows.ts"
import fs from 'node:fs';
import { streamSheetRows } from 'excel-bridge';

const blob = await fs.openAsBlob('data.xlsx');

let numbers = 0;
for await (const row of streamSheetRows(blob, { sheet: 0 })) {
  numbers += row.cells.filter(cell => cell.type === 'number').length;
}
console.log(numbers);
```

- **Input** is a `Uint8Array`, an `ArrayBuffer` or a `Blob`, which the reader reads in any order, or a one-way stream, described below. A browser `File` is a `Blob`. In Node.js, `fs.openAsBlob(path)` reads the file from disk in parts instead of loading it whole.
- **`sheet`** is a sheet name or a position from 0, and defaults to the first sheet. A name that is not in the workbook throws an `INVALID_INPUT` error that lists the sheet names.
- **Each row** is `{ index, cells }`. `index` is the row position from 0. `cells` is a `ParsedRow` with the cells `parseExcel` reads, padded with `empty` cells. Rows without cells are skipped, so use `index` to find gaps.
- **Values only.** Dates, formulas, shared formulas and error values read as they do with `ExcelReader`. Styles, merges, validations, hyperlinks and the sheet layout are not read.
- **`maxPartBytes`** (256 MiB by default) caps each part that is read whole, such as `xl/styles.xml`, and each single row. There is no cell limit.
- **Stop early** with `break`. The rest of the sheet is not read.

With bytes or a `Blob`, ZIP64 files (over 4 GB) throw an `UNSUPPORTED` error.

### From a one-way stream

`streamSheetRows` also takes a web `ReadableStream<Uint8Array>`, such as `response.body` from `fetch` or `file.stream()`, and an `AsyncIterable<Uint8Array>`, such as `fs.createReadStream` in Node.js. It reads the stream once, from start to end, so a download or an upload is read while it arrives, without storing it first.

```ts title="stream-from-file.ts"
import fs from 'node:fs';
import { streamSheetRows } from 'excel-bridge';

let rows = 0;
for await (const row of streamSheetRows(fs.createReadStream('data.xlsx'), { sheet: 'Sales' })) {
  rows = row.index + 1;
}
console.log(rows);
```

To read its rows, the reader needs `xl/workbook.xml` and its relationships, which say where the sheet is, and the shared strings and styles, which give text and dates. Writers put these parts in different orders, and the order decides the memory:

- **The parts it needs come before the sheet**, as hucre writes them, and as `ExcelWriter` writes them without `sharedStrings`. The rows stream as they arrive, in the same steady memory as from a `Blob`.
- **The sheet comes before the parts it needs**, as the streaming writer writes it (before `xl/styles.xml`), and as ExcelJS writes it (before `xl/sharedStrings.xml` and `xl/styles.xml`). The reader keeps the sheet's compressed bytes until those parts arrive, then reads it row by row, so memory grows with the compressed size of the sheet.
- **Other sheets** are skipped without being kept. When they come before `xl/workbook.xml`, as ExcelJS and SheetJS write it last, the reader cannot tell which sheet is the one you asked for, so it keeps each sheet compressed until `xl/workbook.xml` arrives.
- **`maxTotalBytes`** (512 MiB by default) caps the compressed bytes kept at once, and `maxPartBytes` caps each sheet kept. Both throw a `LIMIT_EXCEEDED` error.
- **Once the sheet is read**, the reader stops pulling from the stream and cancels it. It also cancels it when you `break`.
- Stored and deflated entries, entries with a data descriptor and ZIP64 entries are read. An encrypted entry throws an `UNSUPPORTED` error.

## Read a legacy .xls file

`parseXls` reads an Excel 97-2003 workbook (`.xls`, the BIFF8 format) into the same `ParsedWorkbook` that `parseExcel` returns, so the code that uses the sheets does not change. `detectSpreadsheetFormat` checks the first bytes of a file and returns `'xlsx'`, `'xls'` or `'unknown'`, so one upload handler can take both formats.

```ts title="read-any.ts"
import fs from 'node:fs';
import { detectSpreadsheetFormat, parseExcel, parseXls } from 'excel-bridge';

const bytes = fs.readFileSync('data.xlsx');

const workbook = detectSpreadsheetFormat(bytes) === 'xls' ? parseXls(bytes) : parseExcel(bytes);
console.log(workbook.sheets.map(sheet => sheet.name));
```

In the browser, `await parseXlsFromFile(file)` reads a `File` or any other `Blob`. Both functions take the same limits as `ExcelReader`; `maxPartBytes` and `maxTotalBytes` cap the size of the workbook stream inside the file.

- **Read:** cell values, dates in both date systems, number formats (`numberFormat` is the only key in `styles`), merged ranges, hidden and very hidden sheets, column widths, row heights, hidden rows and columns, outline levels and freeze panes.
- **Formulas** are read as their cached value, without `formula`. An `.xls` stores formulas as tokens, and they are not turned back into text.
- **Not read:** fonts, fills, borders, alignment, data validation (`validations` is empty), conditional formats, hyperlinks, defined names, comments, images and the document properties (`metadata` is empty). Chart sheets and macro sheets are skipped. A blank cell that only has a format is not listed, so a row ends at its last value.
- **Not supported:** Excel 5.0/95 workbooks (BIFF5) and password-protected files throw an `UNSUPPORTED` error. A password-protected `.xlsx` is stored like an `.xls`, so `detectSpreadsheetFormat` returns `'xls'` for it and `parseXls` throws `UNSUPPORTED`. Files from Excel 2.x to 4.x and `.xlsb` files are not read.

`detectSpreadsheetFormat` only checks the signature. A Word `.doc` starts like an `.xls`, and a `.docx` or an `.xlsb` like an `.xlsx`; the parser then throws `INVALID_FILE`.

## Limits for files you did not make

`new ExcelReader({ maxCells, maxPartBytes, maxTotalBytes, maxSheets })` sets limits for files you did not make. The size limits and `maxSheets` are checked before the sheets are inflated. `maxCells` is checked while a sheet is parsed, after its XML is inflated, so use `maxPartBytes` to bound memory. See [Handle errors and limits](../errors/).

## Rows as objects

To read a table as an array of objects instead of cells, see [Rows as objects](../objects/).
