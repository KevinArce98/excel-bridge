---
title: FAQ
description: Short answers to the questions people ask most about excel-bridge, each with a link to the page that covers it.
group: Reference
groupOrder: 3
order: 6
---

# FAQ

Short answers, each with a link to the page that has the details.

## Why is my date one day off?

A `Date` is written as local wall-clock time, so `new Date(2024, 0, 15)` is 15 January in every time zone. A UTC-midnight date such as `new Date('2024-01-15')` is the evening of 14 January in negative offsets, and that is the day the file shows. Build dates with the local constructor. See [Write values and formulas](../guide/values/#dates).

## Why does `res.send` send a list of numbers?

The writers return a plain `Uint8Array`, not a `Buffer`, and Express 4 sends a `Uint8Array` as JSON. Wrap it: `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`, or pipe the streaming writer. See [Stream big exports](../guide/streaming/#express-and-plain-node).

## Can it keep charts, images or comments?

It depends on how you edit the file. [`fillTemplate` and `patchWorkbook`](../guide/templates/) change cell values and copy every other part through unchanged, so a template's charts, images, comments, pivot tables and macros survive. `Workbook` rebuilds the file from what it models: it keeps notes (Excel's classic comments), Excel tables, sheet protection, print setup, defined names and pictures anchored to cells, but drops charts, threaded comments and pivot tables. To create images, use [`image()`](../guide/images/), to read them, [`readImages()`](../guide/images/#read-images), and for notes and tables, [`note()` and `table()`](../guide/notes-tables/); creating charts and pivot tables is not supported. See [Limits and alternatives](../limitations/).

## Can I fill in a template and keep everything else?

Yes, with [`fillTemplate`](../guide/templates/), which replaces `{{placeholders}}` in cell text, or `patchWorkbook`, which sets cells by address. Both keep charts, macros, defined names, themes and every other part. They change cell values and, with `insertRows`, repeat a template row once per item, but they do not add styles, delete rows or edit sheets. For those, load the file with `Workbook`, which [drops what it does not model](../guide/workbook/#what-it-changes-or-drops).

## How big is it?

It depends on what you import. `ExcelWriter` adds 16.0 KB min+gzip to a browser bundle, `ExcelReader` 14.0 KB, `streamSheetRows` 10.9 KB, `createExcelWorkbookStream` 15.1 KB and everything 73.8 KB. It is not the smallest on every row of the comparison. See [Performance and size](../performance/).

## Is it the fastest?

No. Writing 50,000 rows × 10 columns took about 560 ms, against about 390 ms for hucre and 1430 ms for ExcelJS on the same machine. See [Performance and size](../performance/#write-speed).

## Does it work in Bun, Deno and Cloudflare Workers?

The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. `xlsxResponse` is written for fetch-style servers such as Cloudflare Workers, Deno, Bun, Next.js route handlers and Hono, but CI does not run on Workers. CI runs a smoke test in headless Chromium; Firefox and Safari are not tested. See [where it has been tested](../limitations/#where-it-has-been-tested).

## `npm audit` flags `xlsx`. What are my options?

`xlsx@0.18.5`, the last SheetJS version on npm, has two high-severity advisories: prototype pollution when reading a crafted file, fixed in 0.19.3, and a ReDoS, fixed in 0.20.2. Neither fix is on npm. You can install the SheetJS Community Edition from its own CDN, or move to excel-bridge with a call-by-call map. See [If `npm audit` flags `xlsx`](../migrate/sheetjs/#if-npm-audit-flags-xlsx).

## Is it safe to read files from untrusted users?

Not on its own. The reader has [limits](../guide/errors/#reader-limits) that refuse large files, but a file under every default can still use gigabytes of memory. Cap the upload size, lower the limits and parse in a worker or a separate process that can be restarted. See [Security](../security/) and the [Web Worker recipe](../guide/recipes/#a-web-worker-for-untrusted-uploads).

## Can a user's text turn into a formula?

No. A plain string is always text, even when it starts with `=`. Only `{ formula }` writes a formula, so never pass untrusted input to it. See [Write values and formulas](../guide/values/#formulas).

## Why does my formula show as empty in some apps?

The library never calculates formulas. The file asks Excel to recalculate on open, but a reader that does not calculate shows only the stored value. Pass `{ formula, result }` to store one. See [Write values and formulas](../guide/values/#formulas).

## Does it read or write CSV?

Yes. [`sheetToCsv`](../guide/import-export/) turns a read sheet into RFC 4180 CSV, and `csvToRows` parses CSV into rows the writer takes. ODS and `.xlsb` are not supported; use hucre or SheetJS for those. See [Limits and alternatives](../limitations/).

## Can it read an old .xls file?

Yes. `parseXls` reads an Excel 97-2003 `.xls` into the same `ParsedWorkbook` as `parseExcel`, with values, dates, number formats, merged ranges and layout, but without other styles or formula text. It does not write `.xls`, and it does not read Excel 5.0/95 or password-protected files. See [Read a legacy .xls file](../guide/reading/#read-a-legacy-xls-file).

## Can it read a huge file without loading it whole?

Yes, the values of one sheet. [`streamSheetRows`](../guide/reading/#read-a-large-file-row-by-row) reads it row by row from bytes or a `Blob`, such as `fs.openAsBlob(path)` in Node.js, and does not read styles or layout. `ExcelReader` holds the whole file in memory. For writing, the [streaming writer](../guide/streaming/) produces million-row files without holding them in memory.

## Why is `error instanceof ExcelBridgeError` false?

The ESM and CommonJS builds are separate copies of the class, so `instanceof` can fail across them. Use `isExcelBridgeError(error)` and branch on `error.code`. See [Handle errors and limits](../guide/errors/).

## Why does TypeScript reject my style object?

Without an annotation, TypeScript widens literals such as `align: 'center'` to `string`. Annotate the sheet as `ExcelData`. See [Style cells](../guide/styling/).

## Has the output been tested in Excel?

The files are written for Excel 2016 and later, but CI does not open them in Excel, LibreOffice or Google Sheets. The reader is tested on files written by ExcelJS, SheetJS and hucre, and the `.xls` reader on files written by SheetJS. See [Limits and alternatives](../limitations/#where-it-has-been-tested).
