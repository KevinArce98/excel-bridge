---
title: API reference
description: Every export of excel-bridge with its signature, grouped by what you use it for.
group: Reference
groupOrder: 3
order: 1
---

# API reference

Everything comes from the package root: `import { ExcelWriter } from 'excel-bridge'`. Import the class or function you need and your bundler ships only that part. The SheetJS compatibility layer is a separate entry, `excel-bridge/sheetjs`: see [SheetJS compatibility](#sheetjs-compatibility). So is `excel-bridge/worker`, which reads and writes in a Web Worker: see [Web Worker](#web-worker).

## Write

| Export | Signature | Notes |
| --- | --- | --- |
| `ExcelWriter` | `new ExcelWriter(options?)` | `createWorkbook(sheets): Blob` for the browser, `createWorkbookBuffer(sheets): Uint8Array` for Node.js. |
| `createExcelFile` | `(data, options?) => Blob` | One sheet from a 2D array. |
| `createExcelFileBuffer` | `(data, options?) => Uint8Array` | The same, as bytes. |
| `createExcelWorkbookStream` | `(sheets, options?) => AsyncGenerator<Uint8Array>` | Chunks of an `.xlsx` for large exports. See [Stream big exports](../guide/streaming/). |
| `streamToBuffer` | `(stream) => Promise<Uint8Array>` | Collect a stream into one buffer. |
| `dataValidation` | `list`, `wholeNumber`, `decimal`, `textLength`, `dateBetween` | Builders that return a `CellValidation`. |
| `hyperlink` | `url`, `email`, `internal` | Builders that return a hyperlink. |
| `image` | `(bytes, range, options?) => SheetImage` | A PNG, JPEG or GIF for a sheet's `images`. See [Add images](../guide/images/). |
| `chart` | `(range, options: ChartOptions) => SheetChart` | A column, bar, line, area, pie, doughnut or scatter chart for a sheet's `charts`. See [Add charts](../guide/charts/). |
| `sheetView` | `(view) => SheetViewPart` | Checks a `SheetView` for `options.view`. See [Lay out sheets](../guide/layout/#sheet-view). |
| `pageSetup` | `(setup) => PageSetupPart` | Checks a `PageSetup` for `options.pageSetup`. See [Printing](../guide/layout/#printing). |
| `definedNames` | `(names) => DefinedNamesPart` | Checks names for the writer's `definedNames` option. See [Defined names](../guide/layout/#defined-names). |
| `note` | `(cell, text, options?: NoteOptions) => SheetNote` | A note for a sheet's `notes`. `NoteOptions` is `{ author?, width?, height?, visible? }`. See [Notes, tables and protection](../guide/notes-tables/). |
| `table` | `(range, options: TableOptions) => SheetTable` | An Excel table for a sheet's `tables`. `TableOptions` is `{ name, style?, showRowStripes?, showColumnStripes?, showFirstColumn?, showLastColumn?, totalsRow?, calculatedColumns? }`. `range` can leave out the end row, as in `A1:D`: see [Add Excel tables](../guide/notes-tables/#add-excel-tables). |
| `sheetRules` | `(rules: SheetRules) => SheetRulesPart` | Validations and conditional formats for a streaming sheet's `rules`. `SheetRules` is `{ validations?, conditionalFormats? }`. See [Notes, tables and rules in a stream](../guide/streaming/#notes-tables-and-rules-in-a-stream). |
| `tableStyle` | `(name, elements: TableStyleElements) => TableStylePart` | A table style of your own, for the writer's `tableStyles` option. See [Table styles of your own](../guide/notes-tables/#table-styles-of-your-own). |
| `dataBar` | `(range, options?: DataBarOptions) => DataBarConditionalFormat` | A data bar with the Excel 2010 options, for a sheet's `conditionalFormats`. See [Excel 2010 data bars and icon sets](../guide/rules/#excel-2010-data-bars-and-icon-sets). |
| `iconSet` | `(range, options: IconSetOptions) => IconSetConditionalFormat` | An icon set with the Excel 2010 sets and custom icons. |
| `sheetProtection` | `(protection?: SheetProtection) => SheetProtectionPart` | Protects a sheet, for `options.protection`. See [Protect a sheet](../guide/notes-tables/#protect-a-sheet). |
| `workbookProtection` | `(protection?: WorkbookProtection) => WorkbookProtectionPart` | Protects the workbook structure, for the writer's `protection` option. |
| `pivotTable` | `(options: PivotTableOptions) => SheetPivotTable` | A pivot table for a sheet's `pivotTables`. See [Pivot tables and threaded comments](../guide/pivots-comments/). |
| `threadedComment` | `(cell, options: ThreadedCommentOptions) => SheetThreadedComment` | An Excel 365 comment thread for a sheet's `threadedComments`. See [Add threaded comments](../guide/pivots-comments/#add-threaded-comments). |
| `createXlsbBuffer` | `(sheets: ExcelData[], options?: XlsbWriterOptions) => Uint8Array` | An Excel Binary Workbook (`.xlsb`) from the same sheets `ExcelWriter` takes. Formulas are written as their `result`. See [Write an .xlsb file](../guide/import-export/#write-an-xlsb-file). |
| `createXlsb` | `(sheets, options?) => Blob` | The same, as a `Blob` with the `.xlsb` MIME type. |
| `createXlsBuffer` | `(sheets, options?: XlsWriterOptions) => Uint8Array` | An Excel 97-2003 `.xls` (BIFF8) from the same `ExcelData` sheets. `XlsWriterOptions` is `{ definedNames? }`. See [Write a legacy .xls file](../guide/import-export/#write-a-legacy-xls-file). |
| `createXls` | `(sheets, options?: XlsWriterOptions) => Blob` | The same, as a `Blob` of type `XLS_CONTENT_TYPE`. |

`ExcelWriterOptions` is `{ creator?, title?, subject?, sharedStrings?, definedNames?, protection?, tableStyles?, transform? }`, where `tableStyles` is a `TableStylePart[]`, and `XlsbWriterOptions` is `{ creator?, title?, subject? }`. `transform` is `(parts: PackageParts) => void`, where `PackageParts` is a `Map<string, string | Uint8Array>` of every part before zipping. Each sheet is an `ExcelData`: `data` plus optional `styles`, `validations`, `mergeCells`, `conditionalFormats`, `hyperlinks`, `images`, `charts`, `notes`, `tables`, `threadedComments`, `pivotTables` and `options`.

`ChartOptions` is `{ type, series?, data?, seriesBy?, title?, legend?, stacked?, xAxis?, yAxis?, secondaryYAxis?, dataLabels?, colors?, gapWidth?, holeSize?, markers?, lines?, smooth?, width?, height?, name?, description? }`. `ChartType` is `'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter'` and `ChartLegendPosition` is `'top' | 'bottom' | 'left' | 'right' | 'topRight'`. A `ChartSeries` is `{ values, categories?, name?, color?, type?, secondaryAxis? }`, where `name` is text or a `ChartSeriesName`, `{ formula, result? }`. A `ChartAxis` is `{ title?, numberFormat?, gridlines?, min?, max? }`, and `ChartDataLabels` is `{ value?, percent?, category?, seriesName? }`. A `ChartDefinition` is the chart part of `ChartOptions`, with `series` required and without `data`, `seriesBy` and the placement.

`SheetProtection` is `{ password?, passwordHash?, selectLockedCells?, selectUnlockedCells?, formatCells?, formatColumns?, formatRows?, insertColumns?, insertRows?, insertHyperlinks?, deleteColumns?, deleteRows?, sort?, autoFilter?, pivotTables?, objects?, scenarios? }`, and `WorkbookProtection` is `{ password?, passwordHash?, lockStructure?, lockWindows? }`. `passwordHash` is four hexadecimal digits or a `PasswordHash`, `{ algorithmName, hashValue, saltValue, spinCount }`. A `Note` is `{ cell, text, author?, width?, height?, visible? }`, and a `TableDefinition` is `TableOptions` plus `range`. `TableStyle` is `` `TableStyleLight${number}` ``, `` `TableStyleMedium${number}` `` or `` `TableStyleDark${number}` ``, and a table's `style` also takes `'none'` or the name of a `tableStyle()`. A totals row entry is a `TotalsRowValue`: a `TotalsRowFunction` (`'sum' | 'average' | 'count' | 'countNums' | 'max' | 'min' | 'stdDev' | 'var'`), `{ label }` or `{ formula }`. `TableStyleElements` maps each `TableStyleElementName` to a `TableStyleElement`, `{ background?, color?, bold?, italic?, underline?, strike?, border? }`, and a `TableStyleDefinition` is `{ name, elements }`.

`PivotTableOptions` is `{ name, source, target, rows, columns?, values, filters?, style?, showGrandTotals? }`, and each `PivotValueField` is `{ field, summarize?, name?, numberFormat? }`. `PivotSummarize` is `'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNums' | 'stdDev' | 'stdDevp' | 'var' | 'varp'`, and `PivotTableStyle` is `` `PivotStyleLight${number}` ``, `` `PivotStyleMedium${number}` `` or `` `PivotStyleDark${number}` ``. A `PivotTableDefinition` is `PivotTableOptions` with `columns` and `filters` always present and every value's `summarize` and `name` filled in. `ThreadedCommentOptions` is `{ author, text, date?, replies?, resolved? }`, each `ThreadedCommentReply` is `{ author, text, date? }`, and a `ThreadedComment` is `ThreadedCommentOptions` plus `cell`.

## Read

| Export | Signature | Notes |
| --- | --- | --- |
| `ExcelReader` | `new ExcelReader(options?)` | `parseFromBuffer(bytes): ParsedWorkbook`, `parseFromFile(file): Promise<ParsedWorkbook>`. |
| `parseExcel` | `(bytes, options?) => ParsedWorkbook` | The same as `parseFromBuffer`, as a function. `bytes` is a `Uint8Array` or an `ArrayBuffer`. |
| `streamSheetRows` | `(input, options?) => AsyncGenerator<StreamedRow>` | One sheet, row by row, for large files. `input` is a `Uint8Array`, an `ArrayBuffer`, a `Blob`, a `ReadableStream<Uint8Array>` or an `AsyncIterable<Uint8Array>` such as a Node.js file stream. See [Read a large file row by row](../guide/reading/#read-a-large-file-row-by-row). |
| `readImages` | `() => ReadImagesPart` | Pass it as `images` to `ExcelReader` or `parseExcel` to read each sheet's pictures. See [Read images](../guide/images/#read-images). |
| `readCharts` | `() => ReadChartsPart` | Pass it as `charts` to read each sheet's charts. See [Read charts](../guide/charts/#read-charts). |
| `readNotes` | `() => ReadNotesPart` | Pass it as `notes` to read each sheet's notes. See [Read notes, tables and protection](../guide/notes-tables/#read-notes-tables-and-protection). |
| `readTables` | `() => ReadTablesPart` | Pass it as `tables` to read each sheet's Excel tables and the workbook's table styles. |
| `readFormatExtensions` | `() => ReadFormatExtensionsPart` | Pass it as `formatExtensions` to read the Excel 2010 options of data bars and icon sets. See [Excel 2010 data bars and icon sets](../guide/rules/#excel-2010-data-bars-and-icon-sets). |
| `readProtection` | `() => ReadProtectionPart` | Pass it as `protection` to read sheet and workbook protection. |
| `readPivotTables` | `() => ReadPivotTablesPart` | Pass it as `pivotTables` to read each sheet's pivot tables as `ParsedPivotTable`s: a `PivotTableDefinition` plus `range`. See [Read pivot tables and threaded comments](../guide/pivots-comments/#read-pivot-tables-and-threaded-comments). |
| `readThreadedComments` | `() => ReadThreadedCommentsPart` | Pass it as `threadedComments` to read each sheet's comment threads. |
| `readStreamStyles` | `() => ReadStreamStylesPart` | Pass it as `styles` to `streamSheetRows` to give each cell its `style`. See [Styles and row layout](../guide/reading/#styles-and-row-layout). |
| `parseXls` | `(bytes, options?) => ParsedWorkbook` | An Excel 97-2003 `.xls` (BIFF8) into the same `ParsedWorkbook`, formula text included. `options` are the `ExcelReaderOptions`. See [Read a legacy .xls file](../guide/reading/#read-a-legacy-xls-file). |
| `parseXlsFromFile` | `(file, options?) => Promise<ParsedWorkbook>` | The same, from a `File` or any `Blob`. |
| `parseXlsb` | `(bytes, options?) => ParsedWorkbook` | An Excel Binary Workbook (`.xlsb`) into the same `ParsedWorkbook`. `options` are the `ExcelReaderOptions`, of which only the limits apply. See [Read an .xlsb file](../guide/reading/#read-an-xlsb-file). |
| `parseXlsbFromFile` | `(file, options?) => Promise<ParsedWorkbook>` | The same, from a `File` or any `Blob`. |
| `detectSpreadsheetFormat` | `(bytes) => SpreadsheetFormat` | `'ods'` for a ZIP whose first entry is the OpenDocument spreadsheet `mimetype`, `'xlsb'` for a ZIP whose `[Content_Types].xml` declares a binary workbook part, `'xlsx'` for any other ZIP, `'xls'` for a compound file signature, `'unknown'` otherwise. |
| `sheetToObjects` | `(sheet, options?) => Row[]` | A sheet as typed objects. See [Rows as objects](../guide/objects/). |
| `isExcelErrorValue` | `(value) => value is ExcelErrorValue` | True for the seven classic error values. |

`ExcelReaderOptions` is `{ maxCells?, maxPartBytes?, maxTotalBytes?, maxSheets?, images?, charts?, notes?, tables?, pivotTables?, threadedComments?, protection?, formatExtensions? }`. See [Handle errors and limits](../guide/errors/). `StreamSheetRowsOptions` is `{ sheet?, maxPartBytes?, maxTotalBytes?, styles?, rowLayout? }`, and a `StreamedRow` is `{ index, cells, height?, hidden?, outlineLevel? }`, where the last three appear only with `rowLayout: true`. With `styles`, the rows are `StreamedRow<StyledCell>`: a `StyledCell` is a `ParsedCell` with `style?: CellStyle<ParsedBorder>`. A `ParsedImage` is `{ data, extension, contentType, range, from, to?, width?, height?, name?, description? }`, where `from` and `to` are `ImageAnchorPoint`s: `{ col, row, colOffset, rowOffset }`. A `ParsedChart` is a `ChartDefinition`, or `{ type: 'unknown' }` for a chart it does not model, plus a `ChartPlacement`: `{ range, from, to?, width?, height?, name?, description? }`.

## Edit

`Workbook` loads, edits and saves. `Workbook.create(parts?: WorkbookParts)`, `Workbook.fromBuffer(bytes, options?)` and `Workbook.fromFile(file, options?)` return a workbook; `toBuffer(options?)` and `toBlob(options?)` save it and take `ExcelWriterOptions`. The methods are listed in [Edit a workbook](../guide/workbook/). `insertRows`, `deleteRows`, `insertColumns` and `deleteColumns` take `(sheet, index, count = 1)`, and `duplicateRow` takes `(sheet, index, count = 1)` and copies row `index` below itself. See [Insert and delete rows and columns](../guide/workbook/#insert-and-delete-rows-and-columns). `getTableStyles()`, `setTableStyle(name, elements)` and `removeTableStyle(name)` keep the workbook's table styles.

The `options` of `fromBuffer` and `fromFile` are a `WorkbookLoadOptions`: the `ExcelReaderOptions` limits plus the `WorkbookParts`, `{ charts?, pivotTables?, threadedComments?, formatExtensions?, unknownParts? }`. Each part keeps one feature and carries its code, so a `Workbook` without them stays small. Without a part, loading drops that feature, `addPivotTable` and `setThreadedComment` throw `INVALID_INPUT`, and `getPivotTables` and `getThreadedComments` return `[]`. A value from another helper throws `INVALID_INPUT`. See [Optional parts](../guide/workbook/#optional-parts).

| Helper | Signature | Pass it as |
| --- | --- | --- |
| `workbookCharts` | `() => WorkbookChartsPart` | `charts`, to keep the charts anchored to cells. |
| `workbookPivotTables` | `() => WorkbookPivotTablesPart` | `pivotTables`, to keep pivot tables and use `addPivotTable`. |
| `workbookThreadedComments` | `() => WorkbookThreadedCommentsPart` | `threadedComments`, to keep threaded comments and use `setThreadedComment`. |
| `workbookFormatExtensions` | `() => WorkbookFormatExtensionsPart` | `formatExtensions`, to keep the Excel 2010 options of data bars and icon sets. |
| `workbookUnknownParts` | `() => WorkbookUnknownPartsPart` | `unknownParts`, to keep the parts the library does not model, such as shapes, sparklines, slicers, pivot tables it cannot rebuild, the theme and macros, and write them back on save. |

`hasMacros` is `true` when the file was loaded with `workbookUnknownParts()` and has a VBA project; `toBuffer` then writes a macro-enabled package, to save as `.xlsm`. See [What a round trip keeps](../guide/workbook/#what-a-round-trip-keeps).

To change cells in an existing file and leave every other byte as it is, use the template functions. See [Fill a template](../guide/templates/).

| Export | Signature | Notes |
| --- | --- | --- |
| `fillTemplate` | `(bytes, data: TemplateData, options?: FillTemplateOptions) => Uint8Array` | Replaces `{{name}}` placeholders. `TemplateData` maps each name to a `TemplateValue`: a `CellValue`, or a `CellValue[][]` block. |
| `patchWorkbook` | `(bytes, edits: PatchEdit[], options?) => Uint8Array` | Each edit is a `CellEdit`, `{ sheet, cell, value }` with `cell` as an A1 reference, or a `LineEdit`: `{ sheet, duplicateRow, count? }`, `{ sheet, insertRows, count?, copyStyle? }` or `{ sheet, deleteRows, count? }` with the row number from 1, or `{ sheet, insertColumns, count? }` or `{ sheet, deleteColumns, count? }` with a column letter. See [Insert and delete rows and columns](../guide/templates/#insert-and-delete-rows-and-columns). |

`TemplateOptions` is `{ maxPartBytes?, maxTotalBytes? }`, the same limits as the reader. `FillTemplateOptions` adds `insertRows?`: with `true`, a block [repeats its template row](../guide/templates/#repeat-a-template-row) instead of overwriting the rows below.

## Objects

| Export | Signature |
| --- | --- |
| `objectsToSheet` | `(rows, columns, options?) => ExcelData` |
| `objectsToStreamingSheet` | `(rows, columns, options?) => StreamingSheetInput` |

## Import and export

| Export | Signature | Notes |
| --- | --- | --- |
| `readSheetWithSchema` | `(sheet, schema, options?) => { rows, errors }` | Typed rows plus a `SchemaRowError` per failing cell. `options` is `{ headerRow?, rowSchema? }`. See [Import and export](../guide/import-export/). |
| `tableToSheet` | `(table, options?) => ExcelData` | An HTML table as writer input. `options` is `{ name?, raw?, headerStyle?, skipHidden? }`. |
| `sheetToCsv` | `(sheet, options?) => string` | RFC 4180 CSV. `options` is `{ delimiter?, lineEnding?, bom?, escapeFormulas? }`. |
| `csvToRows` | `(text, options?) => CellValue[][]` | Parse CSV. `options` is `{ delimiter?, dynamicTyping? }`. |
| `formatCellValue` | `(value, numberFormat?, options?) => string` | The text Excel shows for a value under a number format: sections, conditions, dates, times, fractions, scientific and built-in format ids. `numberFormat` is a format code or a built-in id; `options` is `{ date1904? }`. A `Date` is read as local wall-clock time. |
| `sheetToHtml` | `(sheet, options?) => string` | A read sheet as an HTML `<table>` with escaped, formatted text, merged cells as `rowspan` and `colspan`, and links for `http`, `https` and `mailto` hyperlinks. `options` is `{ id?, editable?, header?, footer? }`. |
| `parseOds` | `(bytes, options?) => ParsedWorkbook` | An OpenDocument spreadsheet (`.ods`) into the same `ParsedWorkbook` as `parseExcel`. `options` are the `ExcelReaderOptions`; `notes: readNotes()` reads comments as notes. See [Read and write OpenDocument](../guide/import-export/#read-and-write-opendocument-ods). |
| `parseOdsFromFile` | `(file, options?) => Promise<ParsedWorkbook>` | The same, from a `File` or any `Blob`. |
| `createOdsBuffer` | `(sheets: ExcelData[], options?: OdsWriterOptions) => Uint8Array` | The `ExcelWriter` input as an `.ods`. `OdsWriterOptions` is `{ creator?, title?, subject? }`. |
| `createOds` | `(sheets, options?) => Blob` | The same, as a `Blob` with the type `ODS_CONTENT_TYPE`. |

## Data grids

| Export | Signature | Notes |
| --- | --- | --- |
| `tanStackTableToSheet` | `(table, options?) => ExcelData` | A TanStack Table v8 or v9 table as writer input. `options` adds `rows?: 'all' \| 'page' \| 'selected'`. See [Export a data grid](../guide/data-grids/). |
| `agGridToSheet` | `(api, options?) => ExcelData` | An AG Grid `GridApi`. `options` adds `formatted?` and `selectedOnly?`. |
| `muiDataGridToSheet` | `(apiRef, options?) => ExcelData` | A MUI X Data Grid `apiRef`. `options` adds `formatted?` and `selectedOnly?`. Throws `INVALID_INPUT` while `apiRef.current` is `null`. |

The three option types, `TanStackTableToSheetOptions`, `AgGridToSheetOptions` and `MuiDataGridToSheetOptions`, extend `GridToSheetOptions`: `{ name?, headerStyle?, groupRows?, freezeHeader?, autoFilter?, autoWidth? }`. The functions take any object with the methods they read, described by `TanStackTableLike`, `TanStackColumnLike`, `TanStackRowLike`, `TanStackRowModelLike`, `AgGridApiLike`, `AgGridColumnLike`, `AgGridRowNodeLike`, `MuiDataGridApiRefLike`, `MuiDataGridApiLike` and `MuiDataGridColumnLike`.

## Deliver

| Export | Signature | Notes |
| --- | --- | --- |
| `downloadXlsx` | `(data, filename?) => void` | Browser only. Throws `UNSUPPORTED` without a `document`. |
| `xlsxResponse` | `(body, filename?, init?) => Promise<Response>` | For fetch-style servers. |
| `toReadableStream` | `(chunks) => ReadableStream<Uint8Array>` | Wrap any async iterable of bytes. |
| `XLSX_CONTENT_TYPE` | `string` | `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`. |
| `ODS_CONTENT_TYPE` | `string` | `application/vnd.oasis.opendocument.spreadsheet`. |
| `XLS_CONTENT_TYPE` | `string` | `application/vnd.ms-excel`, the type of the `Blob` from `createXls`. |

## SheetJS compatibility

`excel-bridge/sheetjs` implements the SheetJS Community Edition API for `.xlsx`, `.xls` and CSV: `import * as XLSX from 'excel-bridge/sheetjs'`. See [Migrate from SheetJS](../migrate/sheetjs/#change-the-import-keep-the-code) for what it covers and what it does not.

| Export | Signature | Notes |
| --- | --- | --- |
| `read` | `(data, options?) => WorkBook` | `.xlsx` or `.xls` bytes, or CSV. `options.type` is `'array'`, `'buffer'`, `'base64'`, `'binary'`, `'string'` or `'file'`. An `.xls` is read with `parseXls`. |
| `readFile` | `(path, options?) => WorkBook` | Node.js only. Also exported as `readFileSync`. |
| `write` | `(workbook, options) => ArrayBuffer \| Uint8Array \| string` | `options.bookType` is `'xlsx'` (the default), `'xls'` or `'biff8'` (both written with `createXlsBuffer`), or `'csv'`; `options.type` picks the return value. |
| `writeFile` | `(workbook, filename, options?) => void` | Writes the file in Node.js and downloads it in the browser. The book type comes from the extension. Also exported as `writeFileSync`. |
| `writeXLSX`, `writeFileXLSX` | Like `write` and `writeFile` | Always `.xlsx`. |
| `utils` | The SheetJS `utils` functions | `aoa_to_sheet`, `json_to_sheet`, `sheet_to_json`, `sheet_to_csv`, `sheet_to_html`, `book_new`, `book_append_sheet`, `encode_cell` and the rest. |
| `SSF` | `{ format, is_date, parse_date_code }` | `format` uses `formatCellValue`. |
| `set_fs`, `set_cptable` | `(module) => void` | `set_fs` gives `readFile` and `writeFile` a file system; `set_cptable` does nothing, since text is UTF-8. |
| `parsedToSheetJs` | `(parsed: ParsedWorkbook, options?) => WorkBook` | Converts reader output to a SheetJS workbook object. |
| `sheetJsToExcelData` | `(workbook, options?) => { sheets, options }` | Converts a SheetJS workbook object to `ExcelWriter` input. |

The types use the SheetJS names: `WorkBook`, `WorkSheet`, `CellObject`, `CellAddress`, `Range`, `ColInfo`, `RowInfo`, `ParsingOptions`, `WritingOptions`, `Sheet2JSONOpts`, `Sheet2CSVOpts`, `Sheet2HTMLOpts` and the rest.

The package also installs an `excel-bridge` command. `npx excel-bridge migrate-sheetjs [paths...] [--write]` rewrites SheetJS imports to `excel-bridge/sheetjs`; see [Rewrite the imports with the codemod](../migrate/sheetjs/#rewrite-the-imports-with-the-codemod).

## Web Worker

`excel-bridge/worker` runs `ExcelReader` and `ExcelWriter` in a Web Worker: `import { parseExcelInWorker } from 'excel-bridge/worker'`. See [Read and write in a Web Worker](../guide/streaming/#read-and-write-in-a-web-worker).

| Export | Signature | Notes |
| --- | --- | --- |
| `parseExcelInWorker` | `(input, options?: ParseInWorkerOptions) => Promise<ParsedWorkbook>` | `input` is a `Blob`, a `File`, a `Uint8Array` or an `ArrayBuffer`. |
| `createWorkbookInWorker` | `(sheets: ExcelData[], options?: CreateInWorkerOptions) => Promise<Uint8Array>` | The same input as `ExcelWriter`'s `createWorkbookBuffer`. |
| `terminateExcelWorker` | `() => void` | Stops the workers and rejects the calls they were running. |

`WorkerOptions` is `{ workerUrl?, fallback? }`. `ParseInWorkerOptions` is `ExcelReaderOptions` and `WorkerOptions` plus `transfer?`, and `CreateInWorkerOptions` is `ExcelWriterOptions` without `transform`, plus `WorkerOptions`. `excel-bridge/worker-script` is the worker as one file, for `workerUrl`.

## Errors

| Export | Notes |
| --- | --- |
| `ExcelBridgeError` | Extends `Error`. Has `code` (`ExcelBridgeErrorCode`), an optional `limit` (`ReaderLimitName`) and `cause`. |
| `isExcelBridgeError` | `(error) => error is ExcelBridgeError`. Prefer it to `instanceof`. |

## Helpers

| Export | Signature |
| --- | --- |
| `coordinateToIndex` | `(coordinate) => { row, col }`, so `"A1"` is `{ row: 0, col: 0 }`. |
| `indexToCoordinate` | `(row, col) => string`, so `(0, 0)` is `"A1"`. |
| `dateToExcelSerial` | `(date) => number` |
| `excelSerialToDate` | `(serial) => Date` |
| `isDate` | `(value) => value is Date`, true only for a valid `Date`. |
| `calculateColumnWidths` | `(data) => number[]`, the widths `autoWidth` would use. |
| `EXCEL_LIMITS` | Excel's own limits: rows, columns, cell length, hyperlinks. |
| `NUMBER_FORMATS` | Common `numberFormat` codes. See [Number format presets](../guide/styling/#number-format-presets). |
| `currencyFormat` | `(symbol, options?) => string`, a currency format code. |

## ExcelBridge

`ExcelBridge` puts `read`, `readFromFile`, `write`, `writeBuffer`, `Reader`, `Writer`, `Workbook`, `coordinateToIndex` and `indexToCoordinate` on one object. It suits scripts and prototypes.

> [!NOTE]
> Bundlers keep an object whole, so even one `ExcelBridge.write` call ships the reader too. In browser code, import the named exports.

## Types

The types you will use most. Every type is exported from the package root.

```ts title="values.d.ts" check=false
type CellValue =
  | string | number | boolean | Date | null | undefined
  | FormulaCell | TextCell | ErrorCell | RichTextCell;

interface FormulaCell { formula: string; result?: FormulaResult }
type FormulaResult = string | number | boolean | Date | ErrorCell;
interface TextCell { text: string }
interface ErrorCell { error: ExcelErrorValue }
type ExcelErrorValue = '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A';
interface RichTextCell { richText: RichTextRun[] }
interface RichTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
}
```

```ts title="sheets.d.ts" check=false
interface ExcelData {
  data: CellValue[][];
  styles?: Record<string, CellStyle>;
  validations?: CellValidation[];
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  hyperlinks?: Hyperlink[];
  images?: SheetImage[];
  charts?: SheetChart[];
  notes?: SheetNote[];
  tables?: SheetTable[];
  threadedComments?: SheetThreadedComment[];
  pivotTables?: SheetPivotTable[];
  options?: SheetOptions;
}

interface SheetOptions extends SheetLayout {
  name?: string;
  state?: 'visible' | 'hidden' | 'veryHidden';
  autoWidth?: boolean;
  autoFilter?: AutoFilter;
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  protection?: SheetProtectionPart;
}

interface SheetLayout {
  freezePane?: { row?: number; col?: number };
  columnWidths?: number[];
  rowHeights?: Record<number, number>;
  hiddenRows?: number[];
  hiddenColumns?: number[];
}

interface StreamingSheetInput extends SheetLayout {
  name?: string;
  rows: Iterable<CellValue[]> | AsyncIterable<CellValue[]>;
  styles?: Record<string, CellStyle>;
  mergeCells?: string[];
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  images?: SheetImage[];
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  protection?: SheetProtectionPart;
}
```

```ts title="styles.d.ts" check=false
interface CellStyle<Border extends CellBorder = CellBorder> {
  background?: string;
  border?: Border;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  textRotation?: number;
  indent?: number;
  shrinkToFit?: boolean;
  numberFormat?: string;
  locked?: boolean;
  hidden?: boolean;
}

type CellBorder = boolean | BorderSide | BorderSides;
type BorderSide = BorderStyleName | BorderLine;
interface BorderLine { style: BorderStyleName; color?: string }
type BorderSides = {
  left?: BorderSide; right?: BorderSide; top?: BorderSide; bottom?: BorderSide;
  diagonal?: BorderSide; diagonalUp?: boolean; diagonalDown?: boolean;
};
type BorderStyleName =
  | 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair'
  | 'mediumDashed' | 'dashDot' | 'mediumDashDot' | 'dashDotDot' | 'mediumDashDotDot'
  | 'slantDashDot';
```

```ts title="parsed.d.ts" check=false
type ParsedCell =
  | ParsedStringCell | ParsedNumberCell | ParsedBooleanCell
  | ParsedDateCell | ParsedErrorCell | ParsedEmptyCell;

interface ParsedCellBase {
  coordinate: string;
  rowIndex: number;
  columnIndex: number;
  formula?: string;
}

interface ParsedStringCell extends ParsedCellBase { type: 'string'; value: string; richText?: RichTextRun[] }
interface ParsedNumberCell extends ParsedCellBase { type: 'number'; value: number }
interface ParsedErrorCell extends ParsedCellBase { type: 'error'; value: ExcelErrorValue | (string & {}) }

interface ParsedSheet extends SheetLayout {
  name: string;
  data: ParsedRow[];
  validations: CellValidation[];
  state?: 'hidden' | 'veryHidden';
  styles?: Record<string, CellStyle<ParsedBorder>>;
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  images?: ParsedImage[];
  charts?: ParsedChart[];
  notes?: Note[];
  tables?: TableDefinition[];
  pivotTables?: ParsedPivotTable[];
  threadedComments?: ThreadedComment[];
  protection?: SheetProtection;
}

interface ParsedWorkbook {
  sheets: ParsedSheet[];
  definedNames?: DefinedNameInput[];
  tableStyles?: TableStyleDefinition[];
  protection?: WorkbookProtection;
  date1904?: boolean;
  metadata: { created?: string; modified?: string; creator?: string; title?: string; subject?: string };
}
```

The other cell shapes, `ParsedBooleanCell`, `ParsedDateCell` and `ParsedEmptyCell`, follow the table in [Read a workbook](../guide/reading/). `ParsedRow` is an array of `ParsedCell`. `ParsedBorder` is `true` or `BorderLines`, an object with a `BorderLine` entry for each side that has a line, plus `diagonal`, `diagonalUp` and `diagonalDown` when the cell has a diagonal line.

`ConditionalFormat` is a `CellValueConditionalFormat`, `ExpressionConditionalFormat`, `ColorScaleConditionalFormat`, `DataBarConditionalFormat` (`{ type: 'dataBar', range }` plus the `DataBarOptions`: `color?`, `min?`, `max?`, `showValue?`, `gradient?`, `borderColor?`, `negativeFillColor?`, `negativeBorderColor?`, `axisColor?`, `axisPosition?`, `direction?`, `minLength?`, `maxLength?`) or `IconSetConditionalFormat` (`{ type: 'iconSet', range }` plus the `IconSetOptions`: `iconSet: IconSetName`, `thresholds?`, `reverse?`, `showValue?`, `icons?: IconSetIcon[]`). A `ConditionalFormatThreshold` is `{ type: 'min' | 'max' }` or `{ type: 'num' | 'percent' | 'percentile' | 'formula', value }`; a data bar's `DataBarThreshold` adds `{ type: 'autoMin' | 'autoMax' }`. An `IconSetIcon` is `{ set: IconSetName | 'NoIcons', index }`. See [Add rules](../guide/rules/).

### All the other types

`AutoFilter`, `BorderLines`, `BorderSideName`, `CellValidation`, `CellValueConditionalFormat`, `ChartAxis`, `ChartDataLabels`, `ChartDefinition`, `ChartLegendPosition`, `ChartOptions`, `ChartPlacement`, `ChartSeries`, `ChartSeriesName`, `ChartType`, `ColorScaleConditionalFormat`, `ConditionalFormat`, `ConditionalFormatExtension`, `ConditionalFormatOperator`, `ConditionalFormatStyle`, `ConditionalFormatThreshold`, `ConditionalFormatValue`, `CsvToRowsOptions`, `CurrencyFormatOptions`, `DataBarAxisPosition`, `DataBarConditionalFormat`, `DataBarDirection`, `DataBarOptions`, `DataBarThreshold`, `DataValidationOperator`, `DataValidationType`, `DefinedNameInput`, `DefinedNamesPart`, `DeleteColumnsEdit`, `DeleteRowsEdit`, `DuplicateRowEdit`, `ExcelBridgeErrorCode`, `ExcelBridgeErrorOptions`, `ExcelReaderOptions`, `ExcelWriterOptions`, `ExpressionConditionalFormat`, `ExternalHyperlink`, `FormatCellValueOptions`, `FormatExtensionSheet`, `FormattableValue`, `HtmlTableCellLike`, `HtmlTableLike`, `HtmlTableRowLike`, `Hyperlink`, `HyperlinkOptions`, `IconSetConditionalFormat`, `IconSetIcon`, `IconSetName`, `IconSetOptions`, `ImageAnchorPoint`, `ImageOptions`, `ImportSchema`, `InferSchemaRow`, `InsertColumnsEdit`, `InsertRowsEdit`, `InternalHyperlink`, `LineEdit`, `Note`, `NoteOptions`, `ObjectCellValue`, `ObjectsToSheetOptions`, `ObjectsToStreamingSheetOptions`, `PackageParts`, `PageMargins`, `PageSetup`, `PageSetupPart`, `PaperSize`, `ParsedChart`, `ParsedImage`, `ParsedPivotTable`, `PasswordHash`, `PatchEdit`, `PivotSummarize`, `PivotTableDefinition`, `PivotTableOptions`, `PivotTableStyle`, `PivotValueField`, `ReadChartsPart`, `ReadColumn`, `ReaderLimitName`, `ReadFormatExtensionsPart`, `ReadImagesPart`, `ReadNotesPart`, `ReadPivotTablesPart`, `ReadProtectionPart`, `ReadSheetWithSchemaOptions`, `ReadStreamStylesPart`, `ReadTablesPart`, `ReadThreadedCommentsPart`, `SchemaField`, `SchemaFieldType`, `SchemaReadResult`, `SchemaRowError`, `SchemaRowErrorReason`, `SheetChart`, `SheetImage`, `SheetNote`, `SheetPivotTable`, `SheetProtection`, `SheetProtectionPart`, `SheetRules`, `SheetRulesPart`, `SheetState`, `SheetTable`, `SheetThreadedComment`, `SheetToCsvOptions`, `SheetToHtmlOptions`, `SheetToObjectsOptions`, `SheetView`, `SheetViewPart`, `SpreadsheetFormat`, `StandardSchemaIssue`, `StandardSchemaResult`, `StandardSchemaV1`, `StreamingColumn`, `StyledCell`, `TableDefinition`, `TableOptions`, `TableStyle`, `TableStyleBorder`, `TableStyleBorderSides`, `TableStyleDefinition`, `TableStyleElement`, `TableStyleElementName`, `TableStyleElements`, `TableStylePart`, `TableToSheetOptions`, `ThreadedComment`, `ThreadedCommentOptions`, `ThreadedCommentReply`, `TotalsRowFunction`, `TotalsRowValue`, `WorkbookChartsPart`, `WorkbookFormatExtensionsPart`, `WorkbookLoadOptions`, `WorkbookMetadata`, `WorkbookParts`, `WorkbookPivotTablesPart`, `WorkbookProtection`, `WorkbookProtectionPart`, `WorkbookThreadedCommentsPart`, `WorkbookUnknownPartsPart`, `WriteColumn` and `XlsWriterOptions`.
