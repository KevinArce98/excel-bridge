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

- **Creating charts, comments, Excel tables, pivot tables, rich text, diagonal borders.** The writer and `Workbook` do not support them. ExcelJS and hucre cover many of them. To keep the ones a template already has, see below. Images are written with [`image()`](../guide/images/) but not read back.
- **Editing a file beyond cell values while keeping everything you did not touch.** `Workbook` rebuilds the file from what it models, so anything else is dropped. [`fillTemplate` and `patchWorkbook`](../guide/templates/) keep every other part, including charts, images, pivots and macros, but they only change cell values: they do not insert rows, add styles or edit sheets. hucre's `openXlsx` and `saveXlsx` keep the parts they do not model.
- **Reading a very large file from a one-way stream, or with its styles.** [`streamSheetRows`](../guide/reading/#read-a-large-file-row-by-row) reads values row by row from bytes or a `Blob`, but not from a one-way `ReadableStream`, and it does not read styles or layout.
- **ODS or legacy `.xls` and `.xlsb`.** Use hucre or SheetJS. CSV is covered by [`sheetToCsv` and `csvToRows`](../guide/import-export/).

## Where it has been tested

| Environment | Support |
| --- | --- |
| Node.js | `^20.19.0`, `^22.13.0` or `>=24`, matching `engines`. The test suite runs on the lowest supported versions, 20.19.0 and 22.13.0, and on the latest Node 20, 22 and 24. |
| Browsers | CI runs a smoke test in headless Chromium: it writes with `ExcelWriter`, reads with `parseExcel` and `ExcelReader.parseFromFile`, round trips a `Workbook` through a `Blob` and downloads a file with `downloadXlsx`. Firefox and Safari are not tested. The code targets ES2022 and needs `File` and `Blob`. |
| Module formats | ESM (`import`) and CommonJS (`require`). |
| Bun and Deno | The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. |
| Excel | Written for Excel 2016 and later, but CI does not open the output in Excel or Google Sheets. The reader is tested on files written by ExcelJS, SheetJS and hucre. |
| LibreOffice | CI converts a workbook with styles, borders, merges, validation, conditional formats, hyperlinks, freeze panes and formulas to CSV and `.xlsx` with LibreOffice Calc, checks the CSV values and reads the saved `.xlsx` back. |

## Writing

- **Formulas recalculate on open.** The workbook asks Excel to recalculate every formula when it loads. A formula without a `result` carries no stored value, so a reader that does not calculate shows it empty: SheetJS with default options skips the cell, and openpyxl with `data_only` returns `None`.
- **Dates are local wall-clock values.** `new Date(2024, 0, 15)` is written as 15 January in every time zone, with the built-in short date format unless the cell's style has a date `numberFormat`. A UTC-midnight date falls on the previous day in negative offsets, and a local time inside a daylight-saving gap moves forward.
- **Borders cover the four sides**, with 13 line styles and RGB colours. There are no diagonal borders, and no borders in conditional formats.
- **Layout defaults.** A row without a height uses Excel's default. The default row height and column width are not written or kept; outline levels are.
- **AutoFilter ranges only.** Filter criteria and sort state are not written or read.
- **Hyperlink schemes.** The writer accepts `http:`, `https:`, `mailto:` and locations inside the workbook.
- **The streaming writer** does not support `validations`, `conditionalFormats`, `sharedStrings` or a sheet `state`, and it always writes strings inline. Its `autoWidth` measures only the first `autoWidthRows` rows.

## Reading

The reader is not hardened for untrusted files beyond its [limits](../guide/errors/). `ExcelReader` holds the whole file in memory. [`streamSheetRows`](../guide/reading/#read-a-large-file-row-by-row) holds the shared strings and one row.

A shared-formula follower is read with the master's formula moved to its own cell, as Excel shows it. Images are not read.

## What it does not claim

- It is not the smallest on every row of the comparison. See [Performance and size](../performance/).
- It is not the fastest: hucre writes the benchmark workload faster (about 390 ms against 560 ms).
- Nothing here says a file was tested in Excel or Google Sheets, because CI does not open one there. LibreOffice is the only application CI opens files in.
