---
title: Limits and alternatives
description: What excel-bridge does not do, the cases it reads wrong, where it has been tested, and when another library is the better choice.
group: Reference
groupOrder: 3
order: 3
---

# Limits and alternatives

excel-bridge writes reports and reads them back. It does not cover everything, and this page says where it stops.

## When another library fits better

- **Creating charts, pivot tables or threaded comments.** The writer and `Workbook` do not support them. To keep the ones a template already has, see below. Images are written with [`image()`](../guide/images/), read with `readImages()` and kept by `Workbook`, but only pictures anchored to cells. Notes, Excel tables, rich text, diagonal borders and sheet protection are supported: see [Notes, tables and protection](../guide/notes-tables/) and [Style cells](../guide/styling/).
- **Editing a file beyond cell values while keeping everything you did not touch.** `Workbook` rebuilds the file from what it models, so anything else is dropped. [`fillTemplate` and `patchWorkbook`](../guide/templates/) keep every other part, including charts, images, pivots and macros. They change cell values and can [repeat a template row](../guide/templates/#repeat-a-template-row), but they do not add styles, delete rows or columns, or edit sheets. hucre's `openXlsx` and `saveXlsx` keep the parts they do not model.
- **Reading a very large file with its styles.** [`streamSheetRows`](../guide/reading/#read-a-large-file-row-by-row) reads values row by row from bytes, a `Blob` or a one-way stream, but it does not read styles, layout or images. From a one-way stream it keeps a sheet compressed in memory when the sheet comes before the parts it needs, and every sheet when they all come before `xl/workbook.xml`.
- **ODS, `.xlsb`, writing `.xls`, or the styles and formulas of an `.xls`.** Use hucre or SheetJS. [`parseXls`](../guide/reading/#read-a-legacy-xls-file) reads the values and layout of an Excel 97-2003 `.xls`, but not Excel 5.0/95 or password-protected files. CSV is covered by [`sheetToCsv` and `csvToRows`](../guide/import-export/).

## Where it has been tested

| Environment | Support |
| --- | --- |
| Node.js | `^20.19.0`, `^22.13.0` or `>=24`, matching `engines`. The test suite runs on the lowest supported versions, 20.19.0 and 22.13.0, and on the latest Node 20, 22 and 24. |
| Browsers | CI runs a smoke test in headless Chromium: it writes with `ExcelWriter`, reads with `parseExcel` and `ExcelReader.parseFromFile`, round trips a `Workbook` through a `Blob` and downloads a file with `downloadXlsx`. Firefox and Safari are not tested. The code targets ES2022 and needs `File` and `Blob`. |
| Module formats | ESM (`import`) and CommonJS (`require`). |
| Bun and Deno | The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. |
| Excel | Written for Excel 2016 and later, but CI does not open the output in Excel or Google Sheets. The reader is tested on files written by ExcelJS, SheetJS and hucre. The `.xls` reader is tested on files written by SheetJS 0.20.3 and on BIFF8 records built by the tests, not on files saved by Excel. |
| LibreOffice | CI converts a workbook with styles, borders, merges, validation, conditional formats, hyperlinks, freeze panes and formulas to CSV and `.xlsx` with LibreOffice Calc, checks the CSV values and reads the saved `.xlsx` back. |

## Writing

- **Formulas recalculate on open.** The workbook asks Excel to recalculate every formula when it loads. A formula without a `result` carries no stored value, so a reader that does not calculate shows it empty: SheetJS with default options skips the cell, and openpyxl with `data_only` returns `None`.
- **Dates are local wall-clock values.** `new Date(2024, 0, 15)` is written as 15 January in every time zone, with the built-in short date format unless the cell's style has a date `numberFormat`. A UTC-midnight date falls on the previous day in negative offsets, and a local time inside a daylight-saving gap moves forward.
- **Borders cover the four sides and the diagonal**, with 13 line styles and RGB colours. There are no borders in conditional formats.
- **Data bars and icon sets** are written in the Excel 2007 format, without the Excel 2010 extensions: no negative-value axis, no solid fill and no newer icon sets such as `3Stars`.
- **Notes** are plain text, sized against the default column width and row height. Threaded comments are not written.
- **Excel tables** need a text header row, and their totals row uses the built-in functions only; a custom totals formula or a table style of your own is not written.
- **Sheet and workbook protection is not encryption.** A plain password is stored as Excel's legacy 16-bit hash, and only printable ASCII passwords are accepted. Anyone can remove the protection by editing the file.
- **`transform`** patches parts without checking them, and the streaming writer does not call it.
- **Layout defaults.** A row without a height uses Excel's default. The default row height and column width are not written or kept; outline levels are.
- **AutoFilter ranges only.** Filter criteria and sort state are not written or read.
- **Hyperlink schemes.** The writer accepts `http:`, `https:`, `mailto:` and locations inside the workbook.
- **The streaming writer** does not support `validations`, `conditionalFormats`, `notes`, `tables`, `sharedStrings`, `transform` or a sheet `state`, and it always writes strings inline. Its `autoWidth` measures only the first `autoWidthRows` rows.

## Reading

The reader is not hardened for untrusted files beyond its [limits](../guide/errors/). `ExcelReader` holds the whole file in memory. [`streamSheetRows`](../guide/reading/#read-a-large-file-row-by-row) holds the shared strings and one row, plus the compressed sheet when a one-way stream sends the sheet before the parts it needs.

A shared-formula follower is read with the master's formula moved to its own cell, as Excel shows it. Images are read only when you pass `images: readImages()`, and only pictures anchored to cells. Charts and threaded comments are not read. A table without a header row is skipped, and formatting inside a note is read as plain text. A colour with a `tint` is computed with the formula the file format gives. It has not been compared with Excel itself, so it can differ slightly from what Excel shows. ZIP64 files (over 4 GB) are read only from a one-way stream.

[`parseXls`](../guide/reading/#read-a-legacy-xls-file) reads an Excel 97-2003 `.xls` (BIFF8): cell values, dates in both date systems, number formats, merged ranges, hidden sheets, column widths, row heights, hidden rows and columns, outline levels and freeze panes. Formulas are read as their cached value without the formula text. Other styles, data validation, conditional formats, hyperlinks, defined names, comments, images and document properties are not read; chart and macro sheets are skipped; and a blank cell that only has a format is not listed. Excel 5.0/95 (BIFF5), Excel 2.x to 4.x and password-protected files are not read. Every sector chain and record is checked against the file and the reader limits, and the tests corrupt valid files to check that only an `ExcelBridgeError` is thrown.

Built-in number formats are read as format codes, so a cell with Excel's percentage format reads with `numberFormat: '0.00%'`. `formatCellValue` renders the text Excel shows for a format, but it does not know the column width: `General` keeps up to 11 characters, `*` fill characters are dropped and the system date formats (`[$-F800]`, `[$-F400]`) render their written pattern.

## The SheetJS compatibility layer

`excel-bridge/sheetjs` covers the SheetJS Community Edition API for `.xlsx` and CSV only. It does not read legacy `.xls` files (they throw `UNSUPPORTED`), ODS, `.xlsb` or HTML, and it has no `XLSX.stream`, cell styles (`.s`), comments, dense sheets or array formulas. The full list, with the reading and writing details that differ from SheetJS, is in [What the compatibility layer does not cover](../migrate/sheetjs/#what-the-compatibility-layer-does-not-cover).

## What it does not claim

- It is not the smallest on every row of the comparison. See [Performance and size](../performance/).
- It is not the fastest: hucre writes the benchmark workload faster (about 390 ms against 560 ms).
- Nothing here says a file was tested in Excel or Google Sheets, because CI does not open one there. LibreOffice is the only application CI opens files in.
