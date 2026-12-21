---
title: Stream big exports
description: Write million-row files without holding them in memory, and send them to a browser, an Express handler or a fetch-style server.
group: Guide
groupOrder: 2
order: 8
---

# Stream big exports

For exports too large to hold in memory, `createExcelWorkbookStream` yields the `.xlsx` as `Uint8Array` chunks. Rows come from a sync or async iterable, so they never all live in memory at once.

```ts title="stream-to-disk.ts"
import fs from 'node:fs';
import { createExcelWorkbookStream, streamToBuffer } from 'excel-bridge';

function* generateRows() {
  yield ['Id', 'Name', 'Value'];
  for (let id = 1; id <= 1_000; id++) yield [id, `Row ${id}`, id * 2];
}

const out = fs.createWriteStream('big.xlsx');
for await (const chunk of createExcelWorkbookStream([{ name: 'Data', rows: generateRows() }])) {
  out.write(chunk);
}
out.end();

const bytes = await streamToBuffer(createExcelWorkbookStream([{ name: 'Data', rows: generateRows() }]));
```

Pipe the chunks straight to disk, or collect them with `streamToBuffer` when you still need one buffer. The example makes 1,000 rows. Change the loop to `1_000_000` for a million: the rows are produced one at a time.

The stream compresses with the runtime's `CompressionStream`, so it needs Node.js 22.13, Chrome or Edge 103, Firefox 113 or Safari 16.4, or later, or a current Bun or Deno release. Elsewhere it throws an `ExcelBridgeError` with code `UNSUPPORTED` before it reads a row, and `ExcelWriter` still works.

## What a streaming sheet supports

A `StreamingSheetInput` takes `name`, `rows`, `styles`, `freezePane`, `columnWidths`, `rowHeights`, `hiddenRows`, `hiddenColumns`, `rowOutlineLevels`, `columnOutlineLevels`, `view`, `pageSetup`, `protection`, `mergeCells`, `autoFilter`, `hyperlinks`, `images`, `notes`, `tables` and `rules`. Rows can hold rich text. Pass the final filter range, links, images, notes and rules up front: they are validated, and the range is written to the workbook part, before the first row. Build `view` with `sheetView()`, `pageSetup` with `pageSetup()`, `protection` with `sheetProtection()` and `rules` with `sheetRules()`. `definedNames([...])` and `protection: workbookProtection(...)` go in the stream's options, as with `ExcelWriter`.

`autoWidth: true` sizes the columns from the first `autoWidthRows` rows (1,000 by default), which the stream holds in memory before it writes them. Explicit `columnWidths` win.

It does not support `charts`, `threadedComments`, `pivotTables`, `sharedStrings`, `transform` or a sheet `state`. Use `ExcelWriter` or `Workbook` when you need those.

To stream a list of objects with a header row, see [Rows as objects](../objects/).

## Notes, tables and rules in a stream

A streaming sheet takes the same notes, Excel tables, validations and conditional formats as `ExcelWriter`. A table can leave out its end row, because the stream knows it only once the rows have been written.

```ts title="stream-table.ts"
import fs from 'node:fs';
import { createExcelWorkbookStream, dataValidation, note, sheetRules, table } from 'excel-bridge';

function* orders() {
  yield ['Order', 'Region', 'Status', 'Amount'];
  for (let id = 1; id <= 1_000; id++) {
    yield [id, id % 2 ? 'North' : 'South', id % 3 ? 'Open' : 'Closed', id * 1.5];
  }
}

const out = fs.createWriteStream('orders.xlsx');
for await (const chunk of createExcelWorkbookStream([
  {
    name: 'Orders',
    rows: orders(),
    notes: [note('D1', 'Amounts in EUR')],
    tables: [
      table('A1:D', { name: 'Orders', totalsRow: { Order: { label: 'Total' }, Amount: 'sum' } }),
    ],
    rules: sheetRules({
      validations: [dataValidation.list('C2:C1048576', ['Open', 'Closed'])],
      conditionalFormats: [{ type: 'dataBar', range: 'D2:D1048576' }],
    }),
  },
])) {
  out.write(chunk);
}
out.end();
```

- **An open range**, such as `A1:D`, ends at the last streamed row. With `totalsRow`, the stream writes the totals row below that row. A range with an end row, such as `A1:D500`, works as it does with `ExcelWriter`: the empty cells of its totals row get the `SUBTOTAL` formulas or labels as that row streams, or in a row added after the last one when the rows end before it.
- **The header is checked when its row streams.** A header cell that is empty, not text or repeated stops the stream at that row with an `INVALID_INPUT` error. Two tables with one name, or a table that overlaps merged cells or the `autoFilter`, reject the stream before its first chunk; an open table that grows into merged cells rejects it after the last row.
- **`sheetRules({ validations, conditionalFormats })`** takes the rules `ExcelWriter` takes in `validations` and `conditionalFormats`, and checks them where you call it. Their ranges are fixed up front, so to cover every row use the sheet's last row, 1048576. Rules come after the rows in a sheet, so the stream writes them at the end. They go through a helper so that a stream without rules does not carry their code.
- **Memory stays flat.** The notes are given up front; the stream keeps each table's header and writes the note and table parts after the sheet, so nothing grows with the rows.

## Send a file to the browser

`downloadXlsx(data, filename?)` starts a download from a `Blob` or a `Uint8Array`. It works only where there is a `document`, and it throws an `UNSUPPORTED` error elsewhere. Nothing is touched when you import the package.

```ts title="download.ts" run=false
import { ExcelWriter, downloadXlsx } from 'excel-bridge';

const sheet = { data: [['Product', 'Price'], ['Laptop', 999.99]] };

document.querySelector('button')!.addEventListener('click', () => {
  downloadXlsx(new ExcelWriter().createWorkbook([sheet]), 'Sales 2024');
});
```

The file name is made safe for you: path separators, `: * ? " < > |` and control characters become `_` (a run becomes one `_`), and `.xlsx` is appended once.

## Send a file from a server

For fetch-style servers (Cloudflare Workers, Deno, Bun, Next.js route handlers, Hono), `xlsxResponse(body, filename?, init?)` returns a `Response` with the right `Content-Type` and a `Content-Disposition` that handles non-ASCII names. Give it the stream and it waits for the first chunk, so anything the writer checks up front, such as sheet names and styles, rejects before the response exists and you can still answer with an error status.

```ts title="route-handler.ts" run=false
import { createExcelWorkbookStream, xlsxResponse } from 'excel-bridge';

declare function loadRows(): AsyncIterable<(string | number)[]>;

export async function GET() {
  return xlsxResponse(createExcelWorkbookStream([{ name: 'Data', rows: loadRows() }]), 'report');
}
```

> [!NOTE]
> Once the response has started, a failure while later rows are read cannot change the status. The body errors and the client sees an aborted download.

`toReadableStream(chunks)` turns any async iterable of `Uint8Array` into a `ReadableStream`, if you build the `Response` yourself.

### Express and plain Node

The streaming writer yields `Uint8Array` chunks, which `Readable.from` accepts.

```ts title="express.ts" check=false
import express from 'express';
import { Readable } from 'node:stream';
import { XLSX_CONTENT_TYPE, createExcelWorkbookStream } from 'excel-bridge';

declare function loadRows(): AsyncIterable<(string | number)[]>;

const app = express();

app.get('/report.xlsx', (req, res) => {
  res.setHeader('Content-Type', XLSX_CONTENT_TYPE);
  res.attachment('report.xlsx');
  Readable.from(createExcelWorkbookStream([{ name: 'Data', rows: loadRows() }])).pipe(res);
});
```

> [!NOTE]
> The writers return a plain `Uint8Array`, not a `Buffer`. With a buffer in Express 4, use `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`, because Express 4 sends a `Uint8Array` as JSON.

## Read and write in a Web Worker

`ExcelReader` and `ExcelWriter` are synchronous, so a large file holds up the page while it is read or written. The `excel-bridge/worker` entry runs them in a Web Worker and gives you a promise.

```ts title="worker.ts"
import { createWorkbookInWorker, parseExcelInWorker } from 'excel-bridge/worker';

const workbook = await parseExcelInWorker(file, { maxCells: 1_000_000 });
console.log(workbook.sheets[0].name);

const bytes = await createWorkbookInWorker([{ data: [['Name', 'Qty'], ['Pen', 2]] }]);
console.log(bytes.length);
```

- **`parseExcelInWorker(input, options?)`** takes a `Blob` or `File`, a `Uint8Array` or an `ArrayBuffer` and resolves with the `ParsedWorkbook` that `parseExcel` returns. The options are the `ExcelReaderOptions`; `readImages()`, `readNotes()`, `readTables()` and `readProtection()` are sent as flags and made again in the worker.
- **`createWorkbookInWorker(sheets, options?)`** takes the `ExcelData[]` that `ExcelWriter` takes and resolves with the bytes. Sheets made with `image()`, `note()`, `table()`, `sheetView()`, `pageSetup()`, `sheetProtection()`, `definedNames()` and `workbookProtection()` work as they are. `transform` is a function, which cannot be sent to a worker, so it throws an `INVALID_INPUT` error.
- **No copies where it can be helped.** A `Blob` is sent as it is. Bytes are copied, unless you pass `transfer: true`, which hands the buffer to the worker and leaves yours empty. The written file and the images you read come back without a copy.
- **No bundler setup.** The worker's code is part of the entry and starts from a `blob:` URL. The first call starts one worker for reading and one for writing, and later calls reuse them. `terminateExcelWorker()` stops them and rejects the calls they were running; the next call starts new ones.
- **Where there is no `Worker`**, as in Node.js, or when the browser refuses to start it, the work runs on the current thread. Pass `fallback: false` to get an `UNSUPPORTED` error instead. If a worker stops with an error, the calls it was running fall back the same way, and the next call starts a new worker.
- **In Deno**, an idle worker keeps the process running. Call `terminateExcelWorker()` when you are done.

### With a Content-Security-Policy

Starting a worker from a `blob:` URL needs `blob:` in `worker-src`, or in the directive it falls back to (`child-src`, `script-src`, then `default-src`). If your policy cannot allow it, serve the worker file from your own origin and pass its URL as `workerUrl`. `excel-bridge/worker-script` is that file, `dist/worker/excel-bridge.worker.js`: one worker that reads and writes.

```ts title="worker-url.ts" check=false run=false
import workerUrl from 'excel-bridge/worker-script?url';
import { parseExcelInWorker } from 'excel-bridge/worker';

declare const upload: File;

const workbook = await parseExcelInWorker(upload, { workerUrl });
```

The `?url` import is how Vite gives a file's URL. With another bundler, copy the file to your public folder and pass its path, such as `'/excel-bridge.worker.js'`. Both functions share the worker when they get the same `workerUrl`.
