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

No. Images, charts, comments, Excel tables, pivot tables, print setup and rich text are not supported, and `Workbook` drops them when it saves a file it loaded. ExcelJS and hucre cover many of these. See [Limits and alternatives](../limitations/).

## Can I fill in a template and keep everything else?

Only if the template uses nothing beyond what `Workbook` models. It rebuilds the file from its model, so charts, macros, defined names and themes are dropped. hucre's `openXlsx` and `saveXlsx` keep the parts they do not model. See [Edit a workbook](../guide/workbook/#what-it-changes-or-drops).

## How big is it?

It depends on what you import. `ExcelWriter` adds 13.4 KB min+gzip to a browser bundle, `ExcelReader` 10.1 KB, `createExcelWorkbookStream` 12.7 KB and everything 26.5 KB. It is not the smallest on every row of the comparison. See [Performance and size](../performance/).

## Is it the fastest?

No. Writing 50,000 rows × 10 columns took about 560 ms, against about 390 ms for hucre and 1430 ms for ExcelJS on the same machine. See [Performance and size](../performance/#write-speed).

## Does it work in Bun, Deno and Cloudflare Workers?

The packed package is smoke-tested on Node 22, Bun 1.x and Deno 2.x in CI. `xlsxResponse` is written for fetch-style servers such as Cloudflare Workers, Deno, Bun, Next.js route handlers and Hono, but CI does not run on Workers. Browsers are not run in CI either. See [where it has been tested](../limitations/#where-it-has-been-tested).

## Is it safe to read files from untrusted users?

Not on its own. The reader has [limits](../guide/errors/#reader-limits) that refuse large files, but a file under every default can still use gigabytes of memory. Cap the upload size, lower the limits and parse in a worker or a separate process that can be restarted. See [Security](../security/) and the [Web Worker recipe](../guide/recipes/#a-web-worker-for-untrusted-uploads).

## Can a user's text turn into a formula?

No. A plain string is always text, even when it starts with `=`. Only `{ formula }` writes a formula, so never pass untrusted input to it. See [Write values and formulas](../guide/values/#formulas).

## Why does my formula show as empty in some apps?

The library never calculates formulas. The file asks Excel to recalculate on open, but a reader that does not calculate shows only the stored value. Pass `{ formula, result }` to store one. See [Write values and formulas](../guide/values/#formulas).

## Does it read or write CSV?

No. It handles `.xlsx` only, not CSV, ODS or the legacy `.xls` and `.xlsb`. Use hucre or SheetJS for those. See [Limits and alternatives](../limitations/).

## Can it read a huge file without loading it whole?

No. `ExcelReader` holds the whole file in memory and has no streaming mode. hucre has `streamXlsxRows`. Writing is different: the [streaming writer](../guide/streaming/) produces million-row files without holding them in memory.

## Why is `error instanceof ExcelBridgeError` false?

The ESM and CommonJS builds are separate copies of the class, so `instanceof` can fail across them. Use `isExcelBridgeError(error)` and branch on `error.code`. See [Handle errors and limits](../guide/errors/).

## Why does TypeScript reject my style object?

Without an annotation, TypeScript widens literals such as `align: 'center'` to `string`. Annotate the sheet as `ExcelData`. See [Style cells](../guide/styling/).

## Has the output been tested in Excel?

The files are written for Excel 2016 and later, but CI does not open them in Excel, LibreOffice or Google Sheets. The reader is tested on files written by ExcelJS, SheetJS and hucre. See [Limits and alternatives](../limitations/#where-it-has-been-tested).
