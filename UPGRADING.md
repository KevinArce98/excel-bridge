# Upgrading

Notes for changes that can affect code written against an earlier version. The release notes list
what changed; this file says what to do about it.

## From 3.0 to 3.1

Version 3.1 has no runtime dependencies: its own ZIP and DEFLATE code replaces `fflate`. The API, the supported runtimes and the error codes for valid files are the same, so most code needs no change.

### If you import `fflate` yourself

excel-bridge no longer installs `fflate`. If your code imports it without listing it in your own `package.json`, run `npm install fflate`.

### Files that read differently

- **`streamSheetRows` reads more valid files.** It rejected some sheets with a very long DEFLATE block as `INVALID_FILE`, and it threw `UNSUPPORTED` for a ZIP64 directory in bytes or a `Blob`. Both now read.
- **Damaged files are refused more often.** A part that holds more than its declared size, a truncated part and a wrong ZIP header now throw `INVALID_FILE`. 3.0 could return a part cut short, or empty strings from `streamSheetRows`.
- **An uncompressed part counts its real size.** A ZIP that declares 0 bytes for one no longer gets past `maxPartBytes` and `maxTotalBytes`.
- **The size limits are checked for every part before any part is inflated**, so a file that is both damaged and too large can throw `LIMIT_EXCEEDED` where 3.0 threw `INVALID_FILE`.
- **A part name without the ZIP UTF-8 flag** is read as UTF-8 when it is valid UTF-8, and as Latin-1 otherwise, by every reader.

### Files that are written differently

- **The compressed bytes change**, so a test that compares or hashes whole files needs a new baseline. The XML inside is the same. A sheet of 50,000 rows × 10 columns goes from 2.41 to 2.28 MiB. Free text comes out up to about 4% larger, and a sheet with a single column of integers about 20% larger.
- **65,535 parts or more throw `UNSUPPORTED`.**
- **A system clock outside 1980 to 2107 no longer makes a writer throw.** The file gets the nearest date that ZIP can store.

### Size

Bundle size, min+gzip, measured with the same esbuild call on 2026-12-25:

| Entry | 3.0 | 3.1 |
| --- | ---: | ---: |
| `createExcelWorkbookStream` | 11.3 KB | 11.6 KB |
| `ExcelWriter` | 16.7 KB | 15.2 KB |
| `ExcelReader` | 14.4 KB | 14.4 KB |
| `streamSheetRows` | 11.3 KB | 11.4 KB |
| `Workbook` | 46.9 KB | 46.2 KB |
| `fillTemplate` | 22.0 KB | 21.3 KB |
| Everything | 152.3 KB | 150.2 KB |

An app that imports both `excel-bridge` and `excel-bridge/sheetjs` grows by about 5 KB, because each entry carries its own copy of the ZIP code where the two used to share `fflate`.

## From 2.2 to 3.0

Version 3.0 drops Node.js 20, needs `CompressionStream` for the streaming writer, changes one error code, adds features and reads more of a file. The `2.3.0-rc.N` release candidates carried the same features; there is no 2.3.0 release. Code written for 2.2 keeps working on Node.js 22.13 or later, but the reader returns more, so snapshots of whole parsed files change.

### Node.js 20 is no longer supported

`engines` is now `^22.13.0 || >=24`. Node.js 20 reached its end of life on 30 April 2026, and the test suite no longer runs on it. A package manager with `engine-strict` refuses to install 3.0 on Node.js 20. Stay on 2.2 until you can move to Node.js 22.13 or later.

### The streaming writer needs `CompressionStream`

`createExcelWorkbookStream` now compresses with the runtime's own `CompressionStream('deflate-raw')` instead of fflate. Node.js 22.13, Chrome and Edge 103, Firefox 113 and Safari 16.4 or later have it, as do current Bun and Deno releases. In an older browser the stream throws an `ExcelBridgeError` with code `UNSUPPORTED` before it reads a row; use `ExcelWriter` there, which still compresses with fflate.

The API and the XML inside the file are the same. The compressed bytes differ, so a test that compares or hashes whole files needs a new baseline. A part or a workbook over 4 GiB throws `UNSUPPORTED`. Writing 50,000 rows × 10 columns took more than 50% less time on Node.js 22 and 24 and about 30% less in Chrome 156.

### A forged part size throws `INVALID_FILE`

A ZIP header that declares a part far larger than its compressed bytes can hold, such as 2 GiB for a few hundred bytes, now throws `ExcelBridgeError` with code `INVALID_FILE`. 2.2 threw `LIMIT_EXCEEDED` with `limit: 'maxPartBytes'`. The check comes from fflate 0.8.4, which compares each declared size with the most that DEFLATE can expand the data before it inflates anything, so nothing is allocated in either version. It applies to every API that loads the whole file: `ExcelReader`, `parseExcel`, `Workbook`, `fillTemplate` and `patchWorkbook`. `streamSheetRows` counts the bytes as it inflates them and is unchanged. Installs of 2.2 that resolved fflate 0.8.4 already behave this way.

A declared size that DEFLATE could reach but that is over `maxPartBytes` still throws `LIMIT_EXCEEDED`. If you treat `LIMIT_EXCEEDED` as the sign of a hostile file, treat `INVALID_FILE` the same way.

### Values the reader returns

- **Theme and indexed colours are read** as `#RRGGBB`, for fonts, fills, borders, conditional formats and tab colours. 2.2 left them out, so a font in a file written by ExcelJS or SheetJS, which uses theme colour 1, now reads `color: '#000000'`, and a border in a theme colour reads its colour instead of black.
- **Built-in number formats are read as their format code**, such as `'0.00'` for id 2 and `'0.00%'` for id 10. 2.2 returned only custom formats and the built-in date and time formats. The built-in short date (id 14) still gives no `numberFormat`. A `Workbook` round trip writes these codes as custom formats.
- **More style fields are read**: `strike`, `textRotation`, `indent`, `shrinkToFit`, `locked`, `hidden` and diagonal borders.
- **A string cell with rich text keeps `value` as the joined text and adds `richText`**, the list of runs.
- **`ParsedWorkbook` can have `date1904`**, and `ParsedSheet` and `ParsedWorkbook` can have `notes`, `tables`, `protection` and `images` when you ask for them with `readNotes()`, `readTables()`, `readProtection()` and `readImages()`. Each appears only when the file has it.

### Workbook

- A round trip keeps pictures anchored to cells, notes, Excel tables, sheet and workbook protection, rich text and diagonal borders, which 2.2 dropped.
- `insertRows`, `deleteRows`, `insertColumns`, `deleteColumns` and `duplicateRow` move cells, formulas and ranges the way Excel does. An edit that would cut through an Excel table's header or totals row, or insert or delete columns inside a table, throws `INVALID_INPUT`.
- Charts, pivot tables, threaded comments, the Excel 2010 options of data bars and icon sets, and the parts the library does not model, such as the theme and macros, are still dropped by default, as in 2.2. To keep them, pass their optional parts when you load the file:

```ts
import { Workbook, workbookCharts, workbookUnknownParts } from 'excel-bridge';

const load = (bytes: Uint8Array): Workbook =>
  Workbook.fromBuffer(bytes, {
    charts: workbookCharts(),
    unknownParts: workbookUnknownParts(),
  });
```

  The other three are `pivotTables: workbookPivotTables()`, `threadedComments: workbookThreadedComments()` and `formatExtensions: workbookFormatExtensions()`. See [Optional parts](https://excel-bridge.kevinarias.dev/guide/workbook/#optional-parts).

### Size

Bundle size, min+gzip, measured with the same esbuild call on 2026-12-21:

| Entry | 2.2 | 3.0 |
| --- | ---: | ---: |
| `createExcelWorkbookStream` | 14.3 KB | 11.3 KB |
| `ExcelWriter` | 14.6 KB | 16.7 KB |
| `ExcelReader` | 11.9 KB | 14.4 KB |
| `streamSheetRows` | 8.9 KB | 11.3 KB |
| `Workbook` | 27.2 KB | 46.9 KB |
| `fillTemplate` | 14.2 KB | 22.0 KB |
| Everything | 43.5 KB | 152.3 KB |

fflate 0.8.4 accounts for 0.2 to 0.4 KB of each other entry that zips or unzips.

The streaming writer shrinks because it no longer includes fflate. The writer grows with the new style fields, rich text, data bars, icon sets and the `transform` hook. The reader grows because it reads colours, rich text, the new style fields and the new rules back; reading notes, tables and protection is a separate import. `Workbook` grows most, because a round trip pulls in the reader, the writer and the helpers for images, notes, tables and protection. All five optional parts of `Workbook` together bring it to 77.3 KB. "Everything" more than triples because it now holds the readers and writers for `.xls`, `.xlsb` and ODS, charts and pivot tables; the other new exports add nothing unless you import them.

### New

- `parseXls`, `parseXlsFromFile` and `createXlsBuffer` for Excel 97-2003 `.xls` files, `parseXlsb` and `createXlsbBuffer` for `.xlsb`, `parseOds` and `createOdsBuffer` for OpenDocument spreadsheets, and `detectSpreadsheetFormat` to tell them apart.
- `chart()`, `pivotTable()` and `threadedComment()`, with `readCharts()`, `readPivotTables()` and `readThreadedComments()` to read them back.
- `dataBar()` and `iconSet()` for the Excel 2010 options, with `readFormatExtensions()`, and `tableStyle()` for table styles of your own.
- The optional parts of `Workbook`: `workbookCharts()`, `workbookPivotTables()`, `workbookThreadedComments()`, `workbookFormatExtensions()` and `workbookUnknownParts()`.
- Notes, tables, images and `sheetRules()` in the streaming writer, and `readStreamStyles()` for `streamSheetRows`.
- The `excel-bridge/worker` entry, which reads and writes in a Web Worker.
- The `excel-bridge/sheetjs` entry, a SheetJS-compatible API, and the `excel-bridge migrate-sheetjs` command.
- `formatCellValue` and `sheetToHtml`.
- `note()`, `table()`, `sheetProtection()` and `workbookProtection()`, rich text cells, data bars, icon sets and the writer's `transform` option.
- `readImages()`, `readNotes()`, `readTables()` and `readProtection()`, and `streamSheetRows` from a `ReadableStream` or an `AsyncIterable`.
- `fillTemplate` with `insertRows`, and `patchWorkbook` with edits that duplicate, insert and delete rows and insert and delete columns.
- `tanStackTableToSheet`, `agGridToSheet` and `muiDataGridToSheet`.

## From 2.1 to 2.2

Version 2.2 adds `streamSheetRows`, which reads one sheet a row at a time in a steady amount of memory. It changes no existing behaviour, so code written for 2.1 needs no change. See [Read a large file row by row](https://excel-bridge.kevinarias.dev/guide/reading/#read-a-large-file-row-by-row).

## From 2.0 to 2.1

Version 2.1 adds features and reads one more case correctly. Most code needs no change. The 2.0.1 fix release, published before it, rejects input that used to produce files Excel had to repair, so check its list first if you upgrade straight from 2.0.0.

### Calls that now throw (since 2.0.1)

Each of these throws `ExcelBridgeError` with code `INVALID_INPUT`, where 2.0.0 wrote XML that Excel repaired or refused:

- A row or column index that is not a whole number, including `NaN`, in sheet data, `Workbook.setCellValue` and `Workbook.setCellStyle`. A non-numeric key on the data array, such as `data['total'] = [...]`, now throws `Row index NaN ...` instead of writing `<row r="NaN">`.
- A column width that is `NaN`, negative or over 255. A missing entry (`undefined` or `null`) is skipped, as before for holes.
- A `freezePane` with a negative or fractional `row` or `col`.
- A merge range that is not a valid range, lies outside the sheet, or overlaps another merge range.
- A validation or conditional format whose range is not a valid range or list of ranges, a validation `type` the writer does not know, or an operator outside the eight listed in [Add rules](https://excel-bridge.kevinarias.dev/guide/rules/).
- `dataValidation.list` with an option that contains a comma, or with options longer than 255 characters together. Put such options in cells and pass a range formula such as `formula1: '$Z$1:$Z$80'`.

### Values the reader returns

- **Date-times are exact** (since 2.0.1). 2.0.0 truncated the serial, so about one in nine times of day came back one millisecond early, such as `00:00:06.999` for `00:00:07`.
- **Dates before 1 March 1900 match Excel** (since 2.0.1), in the reader and in `dateToExcelSerial` and `excelSerialToDate`. They used to be one day off, because Excel counts a 29 February 1900 that never existed.
- **Font toggles that are switched off read as off** (since 2.0.1): `<b val="0"/>`, `<i val="false"/>` and `<u val="none"/>` used to read as bold, italic and underline.
- **A number cell holding text such as `12abc` reads as the error `#NUM!`** (since 2.0.1). 2.0.0 read it as `12`.
- **A `cellValue` rule can come back as `{ formula }`** (since 2.0.1). A rule that compares with a cell, such as `<formula>$B$1</formula>`, reads as `value: { formula: '$B$1' }`, and a text operand reads with its doubled quotes undone. `value` and `value2` are typed `ConditionalFormatValue`, so TypeScript code that narrowed them to `string | number` needs a branch for the object.
- **A shared-formula follower has its formula** (2.1). It reads with the master's formula moved to its own cell, such as `A2*2` under a master `A1*2`, where 2.0 returned no `formula`. `Workbook` saves each follower as an ordinary formula.
- **`ParsedSheet` and `ParsedWorkbook` have more fields** (2.1): `rowOutlineLevels`, `columnOutlineLevels`, `view` and `pageSetup` on a sheet, and `definedNames` on the workbook. They appear only when the file sets them, but snapshots of whole parsed files change.

### Output

- **Carriage returns survive a round trip** (since 2.0.1). The writer stores `\r` as `_x000D_`, as Excel does, so `'a\r\nb'` no longer reads back as `'a\nb'`.
- **Equal adjacent column widths are written as one `<col>` run** (since 2.0.1), and a hole in `columnWidths` writes nothing. Files with such widths change bytes but open the same.
- **Merge, validation and conditional format ranges are written in their canonical form** (since 2.0.1), such as `a1:b2` as `A1:B2`.
- **A `Workbook` round trip keeps more** (2.1): outline levels, the sheet view, page setup with print area and print titles, and defined names, which 2.0 dropped.

### Size and speed

Bundle size, min+gzip, measured with the same esbuild call on each version:

| Entry | 2.0.0 | 2.0.1 | 2.1 |
| --- | ---: | ---: | ---: |
| `createExcelWorkbookStream` | 12.4 KB | 12.7 KB | 14.3 KB |
| `ExcelWriter` | 12.9 KB | 13.4 KB | 14.6 KB |
| `ExcelReader` | 9.9 KB | 10.1 KB | 12.0 KB |
| `Workbook` | 22.0 KB | 22.6 KB | 27.3 KB |
| `ExcelBridge` | 22.1 KB | 22.7 KB | 27.4 KB |
| Everything | 25.8 KB | 26.5 KB | 40.9 KB |

The writer grows mainly with outline levels and the hooks for the new options; the reader because it reads sheet views, page setup, outline levels and defined names back and follows shared formulas. `sheetView`, `pageSetup`, `definedNames` and `image` are separate imports that add about 0.2, 1.0, 0.4 and 1.2 KB on top of `ExcelWriter`, and the other new exports, such as `fillTemplate` or `readSheetWithSchema`, add nothing unless you import them. The streaming writer's `autoWidth` keeps the first `autoWidthRows` rows (1,000 by default) in memory before it writes them.

Writing 100,000 × 10 cells that all carry a style with borders takes about 2.1 to 2.6 s instead of 3.3 to 3.6 s, and about 2.0 s instead of 4.2 to 4.5 s when the sheet also has one hyperlink. Reading that file takes about 2.0 s instead of 3.3 s. These were measured on one machine with Node 22, before and after the change.

### New

- `view: sheetView({...})`, `pageSetup: pageSetup({...})`, `rowOutlineLevels` and `columnOutlineLevels` on a sheet, and `definedNames: definedNames([...])` in the writer options. See [Lay out sheets](https://excel-bridge.kevinarias.dev/guide/layout/).
- `image()` for PNG, JPEG and GIF images.
- `NUMBER_FORMATS` and `currencyFormat`.
- `autoWidth` and `images` in the streaming writer.
- `fillTemplate` and `patchWorkbook`, which change cell values and keep every other part of a file.
- `readSheetWithSchema`, `sheetToCsv`, `csvToRows` and `tableToSheet`.
- `parseExcel`, `ExcelReader.parseFromBuffer` and `Workbook.fromBuffer` accept an `ArrayBuffer` (since 2.0.1).

## From 1.x to 2.0

Version 2.0 changes what a plain string means, what the reader and `Workbook` return, and what the package exports. Most code needs a search and a few edits. Do the first step on 1.6, before you upgrade.

### Before you upgrade: write formulas as objects

In 1.x a string that starts with `=` was written as a formula. In 2.0 it is text. The change fails silently: a cell that held `=SUM(A1:A3)` as a formula now shows those characters as text.

| You write | 1.x | 2.0 |
| --- | --- | --- |
| `'=SUM(A1:A3)'` | a formula | the text `=SUM(A1:A3)` |
| `{ formula: 'SUM(A1:A3)' }` | a formula | a formula, same bytes |
| `{ formula: 'x', result: 4 }` | a formula with a stored value | the same |
| `{ text: '=SUM(A1:A3)' }` | text | text, same bytes as the plain string |

`{ formula }` and `{ text }` already exist in 1.6 and mean the same there, so you can migrate first and upgrade after. The files do not change.

Find the strings with this ESLint rule:

```js
{
  rules: {
    'no-restricted-syntax': [
      'error',
      {
        selector: 'Literal[value=/^=/]:not(Property[key.name="text"] > Literal)',
        message: "A string that starts with '=' is text in excel-bridge 2.0. Use { formula: '...' } for a formula.",
      },
      {
        selector: 'TemplateLiteral > TemplateElement.quasis:first-child[value.raw=/^=/]',
        message: "A string that starts with '=' is text in excel-bridge 2.0. Use { formula: '...' } for a formula.",
      },
    ],
  },
}
```

If formulas reach you as strings from a config file, a database or an API, convert them at the boundary. `{ formula }` ignores one leading `=`, so the whole string, `=` included, gives the same bytes as 1.x. This turns formula injection back on for that data, so do it only for data you trust.

```ts
import type { CellValue } from 'excel-bridge';

const asFormulas = (rows: CellValue[][]): CellValue[][] =>
  rows.map(row =>
    row.map(cell =>
      typeof cell === 'string' && cell.startsWith('=') ? { formula: cell } : cell
    )
  );
```

The benefit is that exporting user data can no longer create a formula by accident. Text such as `=== Summary ===` needs no wrapper any more.

### Writing

- **`CellValidation.options` is gone**, in the rules you write and in `ParsedSheet.validations`. A list rule uses `formula1`. `dataValidation.list(range, values)` is unchanged for callers. A hand-written list needs `formula1: '"a,b"'`, and a list without `formula1` throws `Validation at A2:A5 needs formula1`. To read the values of an inline list: `rule.formula1?.match(/^"(.*)"$/s)?.[1].replace(/""/g, '"').split(',')`.
- **`ExcelWriter.addValidation`, `addStyle`, `createSimple` and `createSimpleBuffer` are removed.** Set `data[data.length - 1].validations` and `.styles` yourself, or use `dataValidation`, and use `createExcelFile` or `createExcelFileBuffer` for one sheet.
- **`SheetLayout` is complete.** It now holds `freezePane` and `columnWidths` as well as `rowHeights`, `hiddenRows` and `hiddenColumns`. `calculateColumnWidths` takes `CellValue[][]`.

### Reading

- **`ParsedCell` is a union on `type`.** `cell.value` is no longer `any`. Narrow on `cell.type` and `value` has the right type. An `'error'` cell has `ExcelErrorValue | string`. A formula cell has the type and value of its stored result, and `formula` is absent or non-empty.
- **`ParsedSheet.data` is indexed by row index.** `data[4]` is row 5. A row that is not in the file is a hole, `data.length` is the last row plus one, and an empty `<row>` element is a hole too, so a round trip no longer adds rows. Use `forEach`, `Object.values` or `flat()`. A `for...of` yields `undefined` for a hole, spreading the array turns each hole into `undefined`, and `JSON.stringify` writes `null` for each one: a file whose only row is at index 1,000,000 produces over 5 million characters (5,000,090 for one numeric cell).
- **Rows and cells without an `r` attribute** get the position after the previous one, so `rowIndex` is never `NaN`. Duplicate rows merge, and the later cell wins.
- **A list validation without a source is no longer returned.** A `<dataValidation type="list">` with no `<formula1>` used to read as `{ type: 'list', options: '' }`.
- **`cell.coordinate` comes from the cell's position.** It is built from the row and column, not copied from the cell's `r` attribute, so a cell with `r="B7"` inside the first row reads as `B1`.
- **A shared-formula follower has no `formula`.** It reads as its stored value, which `Workbook` saves as a plain value.
- **Four misreads are fixed.** A workbook in the 1904 date system returns the right dates. An ISO 8601 `t="d"` cell returns a `Date` (a trailing `Z` is ignored). Text that is not `YYYY-MM-DD` or `YYYY-MM-DDTHH:MM[:SS[.fff]]`, such as a date with an offset or a space instead of `T`, reads as a string, which is what Excel shows. Escapes such as `_x000D_` are decoded in text. Only a `frozen` or `frozenSplit` pane becomes `freezePane`; a split pane is no longer read as a freeze pane of that many rows.
- **Text that looks like an escape is written safely.** The writer writes the underscore of text such as `_x000D_` as `_x005F_`, so the text you write is the text you read. Other text is written as before.
- **`ParsedCellStyle` is replaced by `CellStyle`.** A style read from a file can be written back as it is. `CellStyle` takes an optional type argument for the border, with a default, so existing uses keep working.

### Workbook

- **`getCellValue` and `getSheetData` return what they load.** A loaded formula is `{ formula, result? }` and a loaded error is `{ error }`. Text stays text, including text that starts with `=`. Code that compared a value with `'#N/A'` or printed `String(value)` for a formula cell now sees an object. `typeof value === 'object' && value !== null && 'formula' in value` narrows to a formula, and `'error' in value` to an error.
- **Stored formula results are kept.** 1.6 dropped them on save. A result does not change when you edit the cells it depends on, so it can go stale until Excel recalculates on open. To drop one, set the cell to `{ formula: cell.formula }`.
- **`splice` and `unshift` on `getSheetData` rows are safe.** Nothing is tracked by position any more.

### Errors and limits

- **Everything the library raises on purpose is an `ExcelBridgeError`** with a `code` (`INVALID_INPUT`, `INVALID_FILE`, `LIMIT_EXCEEDED` or `UNSUPPORTED`). Messages are unchanged, apart from the cell budget one below. `error.name` is now `ExcelBridgeError`, so code that compared it with `'Error'` should use `isExcelBridgeError(error)` or `error instanceof Error`. A `parseFromBuffer` error keeps the `Failed to parse Excel file:` prefix and puts the original error on `cause`.
- **`new ExcelReader()` has limits.** It refuses files above `maxCells: 5_000_000` (now every cell, not only padding), `maxPartBytes: 268_435_456`, `maxTotalBytes: 536_870_912` and `maxSheets: 1_000`, with `LIMIT_EXCEEDED`. A part that declares a size over its limit is refused before it is inflated. Pass `Infinity` for each to remove the caps. The message `Workbook pads more than 5000000 empty cells to keep rows rectangular` is now `Workbook has at least N cells, counting the empty cells that pad rows, over the limit maxCells of 5000000`.
- **The XML reader is stricter.** A mismatched or unclosed tag, an unquoted attribute and a document that ends early now throw `INVALID_FILE`, where 1.x read what it could. A part with a `DOCTYPE` or in UTF-16 is rejected. A malformed `docProps` part is skipped, so its metadata is empty. A numeric character reference such as `&#233;` is decoded.
- **Files with prefixed XML namespaces read correctly.** A sheet written as `<x:worksheet>` no longer reads as empty.
- **`t="str"` cells with `xml:space="preserve"`**, as SheetJS writes them, read as their text instead of `[object Object]`.

### Removed exports

| Removed | Use instead |
| --- | --- |
| `StyleManager` | Nothing: it only served the XML generators. |
| `generateSheetXml`, `generateSharedStringsXml`, `generateStylesXml`, `generateContentTypesXml`, `generateWorkbookXml`, `generateWorkbookRelsXml`, `generateRootRelsXml`, `generateCorePropsXml`, `generateAppPropsXml`, `generateSheetRelsXml`, `generateColsXml` | `ExcelWriter` or `createExcelWorkbookStream` for whole files. The parts cannot be used alone. |
| `createExcelBlob`, `createExcelBuffer`, `extractExcelFiles`, `validateExcelStructure` | `fflate` directly (`zipSync`, `unzipSync`, `strToU8`, `strFromU8`). Add it to your own dependencies: excel-bridge does not install it since 3.1. |
| `XML_NS`, `CONTENT_TYPES`, `RELATIONSHIP_TYPES`, `CELL_TYPES` | Nothing: the library hard-codes them. |
| `isDateNumFmtId`, `isDateFormatCode`, `validateRowIndex`, `validateColIndex`, `validateCellValue` | Nothing: reader and writer internals. |
| Types `ParsedCellStyle`, `Font`, `Fill`, `Border`, `ExcelStyle`, `CellAlignment`, `ExcelFiles`, `SheetGenerationOptions`, `DefinedName` | `CellStyle` for styles. The others have no replacement. |

`parseExcel`, `createExcelFile`, `createExcelFileBuffer` and `ExcelBridge` stay. `isExcelErrorValue` is new.

### New

- `sheetToObjects`, `objectsToSheet` and `objectsToStreamingSheet`: rows as typed objects.
- `downloadXlsx`, `toReadableStream`, `xlsxResponse` and `XLSX_CONTENT_TYPE`: send a file to a browser or from a server.
- `ExcelBridgeError`, `isExcelBridgeError` and `isExcelErrorValue`.
- Reader options on `ExcelReader`, `parseExcel`, `ExcelBridge.read`, `ExcelBridge.readFromFile`, `Workbook.fromBuffer` and `Workbook.fromFile`.

### Size and speed

Bundle size, min+gzip, measured with the same esbuild call on both versions:

| Entry | 1.6.0 | 2.0 |
| --- | ---: | ---: |
| `createExcelWorkbookStream` | 12.3 KB | 12.4 KB |
| `ExcelWriter` | 12.9 KB | 12.9 KB |
| `ExcelReader` | 28.8 KB | 9.9 KB |
| `Workbook` | 41.0 KB | 22.0 KB |
| `ExcelBridge` | 41.2 KB | 22.1 KB |
| Everything | 43.7 KB | 25.8 KB |

Reading a 50,000 × 10 file takes about 0.27 s instead of 1.5 s, and the peak memory of the benchmark process drops from 859 to 451 MiB (Node 24.19, Apple M4). The reader is faster because it parses the XML with its own tokenizer, and the package now depends on `fflate` alone. Writing is as fast as before.

## From 1.5 to 1.6

Everything you could write in 1.5 still writes the same file, apart from the output notes below.
New features are additive. Four kinds of change can affect code: TypeScript types that widen, a few
calls that now throw, output and reader values that differ, and `Workbook` round trips that keep more.

### Types that widen (TypeScript only)

The runtime values of these do not change, except `ParsedSheet.styles[...].border` (see "Values the
reader returns"), but code that narrows the old types can stop compiling.

- **`CellValue`** also covers `FormulaCell`, `TextCell` and `ErrorCell`. Code that reads values
  (`getCellValue`, `getSheetData`) and checks `typeof value === 'object'` to find a `Date` needs
  `value instanceof Date`. Assigning `getSheetData()` to an array of the old union (`string | number | boolean | Date | null |
  undefined`) needs `CellValue`.
- **Array literals of cell objects** such as `[[{ error: '#N/A' }]]` infer `string` for the error.
  Annotate the array as `CellValue[][]`, or write `{ error: '#N/A' as const }`.
- **`CellStyle.border`** is `CellBorder`: `boolean`, a line style, `{ style, color? }` or per-side
  entries. `ParsedSheet.styles[...].border` is `true` for the plain thin box and an object with one
  entry per side otherwise, so `const border: boolean | undefined = style.border` no longer
  compiles. Truthiness checks still work.
- **`ParsedSheet`, `SheetOptions` and `StreamingSheetInput`** gain `rowHeights`, `hiddenRows` and
  `hiddenColumns`. An exhaustive check over their keys needs the new ones.
- **`generateColsXml(widths, layout?)`** takes a layout object as its second argument and ignores a
  number, so passing it straight to `Array.prototype.map` still runs but no longer type-checks.
  A subclass of `StyleManager` that declares its own private `registerStyle`, `styleIds` or
  `internXf` conflicts with the new private members.

### Calls that now throw

| Input | What to do |
| --- | --- |
| `{ formula: '' }` (or `{ formula: '=' }`) | Pass a formula. The string shorthand `'='` is unchanged. |
| `{ error: '#SPILL!' }` or any error outside the seven classic ones | Use `#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!` or `#N/A`, or write the text with `{ text }`. |
| A row height of 0 or above 409.5, or a hidden row or column index that is not a whole number (rows 0 to 1,048,575, columns 0 to 16,383) | Fix the value. |
| A border line style other than the 13 names, a colour that is not hex, or a truthy value that is not a border (`1`, `'true'`, `{ left: true }`) | Use `true`, a line style, `{ style, color? }` or per-side entries. |
| A border object that mixes `color` with side keys (`{ left: 'thin', color: '#000000' }`) | Put the colour inside each side. TypeScript also rejects `{ left: 'thin', style: 'thin' }`; at runtime its side keys are ignored. |

An object with `formula`, `text` or `error` keys used to be written as the text `[object Object]`, and
`{ formula: 1 }` or `{ text: 1 }` now throw `Cell A1 needs a string formula or text`.
`{}` and `[]` as a `border` (not typed, JavaScript only) used to draw a box and now mean no border.

### Output

- **Equal styles share one entry.** Redundant styles (explicit `false` flags, `#f00` next to
  `#FF0000`, `fontName: 'Calibri'` spelled out, equal conditional-format styles) now collapse, so the
  counts in `styles.xml` and the `s=` indexes can shift. `ExcelReader` returns the same values and
  styles. `border: false` (or `null`, `0`, `''`) no longer adds a second empty border.
- **`generateStylesXml()` without an argument** returns what `generateStylesXml(new StyleManager())`
  returns, which is the `styles.xml` of an `ExcelWriter` file with no styles.
- **A style on a `Date` cell is written.** Bold, fill, border, alignment and a date `numberFormat`
  used to be ignored. A `numberFormat` that is not a date format is still ignored on a `Date` cell,
  and a hyperlink over a `Date` cell now gives it the hyperlink font.
- **A hidden column without a width** is written with width `9.140625`, the default column width in Excel files.
- **Size:** `ExcelWriter` goes from 12.5 to 12.9 KB min+gzip, the streaming writer from 11.9 to
  12.3 KB, `ExcelReader` from 28.2 to 28.7 KB and `Workbook` from 39.9 to 41.0 KB.

### Values the reader returns

- **Cells with a date number format report their style** when it also has a custom number format,
  font, fill, border or alignment, whatever the cell type (a string or an empty cell can carry one),
  and `numberFormat` carries the code for the built-in ids 15 to 22 and 45 to 47. A plain short-date
  cell still reports none, and `Workbook.getCellStyle` changes the same way.
- **`border` on a read style** used to be `true` for any border. It is now `true` only for a thin
  black line on all four sides, and otherwise an object with a `{ style, color? }` entry for each
  side that has a line, for example `{ left: { style: 'thin' } }`. Replace `style.border === true`
  with a truthiness check.
- **An empty numeric value** (`<v></v>`) reads as an empty cell instead of `#NUM!`. A `<col>`
  without a width no longer reads as `NaN`, and a border with `style="none"` no longer reads as a
  border.
- **`rowHeights`, `hiddenRows` and `hiddenColumns`** appear on `ParsedSheet` only for files that
  have them.

### Workbook

- **A round trip now keeps** per-side borders, row heights, hidden rows and hidden columns, date
  cell styles and custom date formats, the seven classic error cells, and text that starts with
  `=`. A file that relied on a save un-hiding rows or columns now keeps them hidden.
- **Loaded errors and `=` text keep their kind when saved.** `getCellValue` and `getSheetData`
  still return the same strings (`'#N/A'`, `'=== Summary ==='`), so code that only reads values is
  unaffected. Writing those strings back with `setCellValue` or `addSheet` stores `'=== Summary ==='`
  as a formula and `'#N/A'` as text, so wrap them in `{ text }` and `{ error }`. Before, a loaded `=== Summary ===` was saved as a
  formula.
- **`removeAutoFilter` shows the rows under the removed range.** Rows hidden by a filter stay
  hidden when you load and save, because the criteria are not kept.
- **Cached formula results are not kept.** Formulas still load as `'=…'` strings and save without a
  result.
- **New:** `setRowHeight`, `getRowHeight`, `setRowHidden`, `isRowHidden`, `setColumnHidden` and
  `isColumnHidden`.

### New and recommended

`{ formula, result? }`, `{ text }` and `{ error }` cells; per-side borders with 13 line styles and
RGB colours; styles on `Date` cells; `rowHeights`, `hiddenRows` and `hiddenColumns` on
`ExcelWriter`, the streaming writer and `Workbook`. Prefer `{ formula }` and `{ text }` in new code:
the `'='` string shorthand stays a formula for all of 1.x, and `{ text }` is the way to store text
that starts with `=`. The exported types `Font`, `Fill`, `Border`, `ExcelStyle` and `CellAlignment`
are no longer used by the library and will be removed in 2.0.

## From 1.4 to 1.5

### Calls that now throw

The writers used to produce a file for these inputs. A file Excel repairs, or that other readers
reject, is worse than an error at the call.

| Input | What to do |
| --- | --- |
| A sheet name over 31 characters, with `\ / ? * [ ] :`, a control character or an apostrophe at either end, the name `History` (Excel reserves it), or two names equal ignoring case | Shorten or rename it. |
| A workbook with no sheets, or with every sheet hidden | Add a sheet, or leave one visible. |
| A colour that is not `#RGB`, `#RRGGBB` or `#AARRGGBB` (`red`, `rgb(…)`) | Convert it to hex. |
| `NaN`, `Infinity` or an invalid `Date` in a cell | Replace it before writing, for example `Number.isFinite(value) ? value : null`. The error names the cell. |

This applies to `ExcelWriter`, `createExcelWorkbookStream`, `Workbook.toBuffer`/`toBlob`, and to
`Workbook.addSheet`, which now also compares names ignoring case.

A workbook loaded with `Workbook.fromBuffer` keeps the names it had. If one is longer than 31
characters, loading works and saving throws; call `workbook.renameSheet(from, to)` first. Formulas
that mention the old name are not rewritten.

The reader throws for a cell or row outside Excel's grid (past column `XFD` or row 1,048,576) and
for a workbook that needs more than 5,000,000 empty cells of padding to keep rows rectangular. Both
used to risk exhausting memory.

### Values the reader returns

- **Error cells** (`#DIV/0!`) used to read as the number `NaN`. They now read as `type: 'error'`
  with the text as the value, so a `switch` over `ParsedCell['type']` needs a case for `'error'`.
  A number that is not finite (`1e999`) reads as the error `#NUM!`.
- **No numeric conversion.** Attribute and text values are returned as they are written. A number
  format `0.00` used to read as `0`, and a sheet name or title `007` as `7`. If you relied on a
  number there, convert it yourself.
- **`ParsedSheet.validations`** holds full rules (`type`, `operator`, `formula1`, `formula2`,
  `allowBlank`) instead of `{ range, options }`. `options` still holds the values of an inline list.
  For other types it is now the first formula with its quotes intact (they used to be stripped), and
  rules of type `none` are no longer returned.
- **`ParsedSheet.state`** is `'hidden'` or `'veryHidden'` for hidden sheets and absent otherwise.
- **`DataValidationType`** gains `'time'` and `'custom'`; an exhaustive `switch` needs both.

`ParsedSheet.data` is unchanged: the rows present in the file, in order. Use `cell.rowIndex` for the
position.

### Workbook

- **Rows stay where they were.** Loading a file with blank rows and saving it used to move every
  later row up while styles and merges stayed put. Rows now keep their position.
- **`getSheetData(name)` can have holes.** For a file with blank rows it is sparse: `length` is the
  last row plus one, `for...of` yields `undefined` for a missing row and `JSON.stringify` writes
  `null`. Use index loops with `?.`, or `forEach`, which skips holes. `getCellValue(sheet, row, col)`
  now agrees with the row in the file.
- **Validations, number formats and hidden sheets survive a save.** Validation messages and the
  error style do not; see the round trip note in the README.
- **New:** `renameSheet`, `getSheetState`, `setSheetState`.

### Packaging

- The `exports` map gives ESM importers `index.d.mts` and CommonJS importers `index.d.ts`, exports
  `./package.json`, and the package declares `"sideEffects": false` and `"type": "commonjs"`.
- The low-level exports (`generate*Xml`, the zip helpers) are no longer called stable.

### Output and size

- The streaming writer deflates every zip entry, so SheetJS 0.18.5 and Java's `ZipInputStream` can
  read its output.
- `ExcelWriter` grows from 12.0 to 12.5 KB min+gzip and `ExcelReader` from 27.6 to 28.2 KB.
