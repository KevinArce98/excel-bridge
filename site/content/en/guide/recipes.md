---
title: Framework recipes
description: Copy-ready excel-bridge code for Next.js, Express, Hono on Cloudflare Workers, React, a React data grid, Vue, a Web Worker and a Node.js script.
group: Guide
groupOrder: 2
order: 10
---

# Framework recipes

Each recipe is the smallest code that works in one framework. The calls are the same everywhere; only the way the bytes reach the user changes.

Snippets that import a framework or use JSX are shown as written for that framework and are not type-checked with these docs, because the framework is not installed here.

## Next.js App Router

A route handler returns the `Response` from `xlsxResponse`. Give it the stream and it waits for the first chunk, so a bad sheet name or style still rejects before the response exists.

```ts title="app/api/report/route.ts" run=false
import { createExcelWorkbookStream, objectsToStreamingSheet, xlsxResponse } from 'excel-bridge';

interface Order {
  id: number;
  customer: string;
  total: number;
}

async function* loadOrders(): AsyncGenerator<Order> {
  for (let id = 1; id <= 100; id++) yield { id, customer: `Customer ${id}`, total: id * 10 };
}

export async function GET() {
  const sheet = objectsToStreamingSheet(
    loadOrders(),
    [
      { key: 'id', header: 'Order', width: 10 },
      { key: 'customer', header: 'Customer', width: 24 },
      { key: 'total', header: 'Total', width: 12 },
    ],
    { name: 'Orders', freezePane: { row: 1 }, headerStyle: { bold: true } }
  );
  return xlsxResponse(createExcelWorkbookStream([sheet]), 'orders');
}
```

## Express

The writers return a plain `Uint8Array`, not a `Buffer`. Express 4 sends a `Uint8Array` as JSON, so wrap it with `Buffer.from` before `res.send`. For a large export, pipe the stream instead.

```ts title="server.ts" check=false
import express from 'express';
import { Readable } from 'node:stream';
import { ExcelWriter, XLSX_CONTENT_TYPE, createExcelWorkbookStream } from 'excel-bridge';

const app = express();

app.get('/report.xlsx', (req, res) => {
  const bytes = new ExcelWriter().createWorkbookBuffer([
    { data: [['Product', 'Price'], ['Laptop', 999.99]], options: { name: 'Sales' } },
  ]);
  res.type(XLSX_CONTENT_TYPE);
  res.attachment('report.xlsx');
  res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength));
});

function* generateRows() {
  yield ['Id', 'Value'];
  for (let id = 1; id <= 100_000; id++) yield [id, id * 2];
}

app.get('/big.xlsx', (req, res) => {
  res.type(XLSX_CONTENT_TYPE);
  res.attachment('big.xlsx');
  Readable.from(createExcelWorkbookStream([{ name: 'Data', rows: generateRows() }])).pipe(res);
});

app.listen(3000);
```

## Hono on Cloudflare Workers

A Hono handler can return any `Response`, so `xlsxResponse` works as it is. `ExcelWriter` keeps the whole file in memory; for large exports on Workers, return the stream as in the Next.js recipe.

```ts title="src/index.ts" check=false
import { Hono } from 'hono';
import { ExcelWriter, xlsxResponse } from 'excel-bridge';

const app = new Hono();

app.get('/report.xlsx', () => {
  const bytes = new ExcelWriter().createWorkbookBuffer([
    { data: [['Region', 'Revenue'], ['North', 1200], ['South', 480]], options: { name: 'Revenue' } },
  ]);
  return xlsxResponse(bytes, 'revenue');
});

export default app;
```

[Stream big exports](../streaming/) lists Cloudflare Workers among the fetch-style servers `xlsxResponse` is written for. CI does not run excel-bridge on Workers; see where it [has been tested](../../limitations/#where-it-has-been-tested).

## React: a download button

`createWorkbook` returns a `Blob`, and `downloadXlsx` starts the download. Build the file in the click handler, so nothing runs while the component renders.

```tsx title="DownloadButton.tsx" check=false
import { ExcelWriter, downloadXlsx } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

interface Product {
  name: string;
  price: number;
}

export function DownloadButton({ products }: { products: Product[] }) {
  const handleClick = () => {
    const sheet: ExcelData = {
      data: [['Product', 'Price'], ...products.map(product => [product.name, product.price])],
      styles: { '0-0': { bold: true }, '0-1': { bold: true } },
      options: { name: 'Products', freezePane: { row: 1 }, autoWidth: true },
    };
    downloadXlsx(new ExcelWriter().createWorkbook([sheet]), 'products');
  };

  return <button onClick={handleClick}>Download .xlsx</button>;
}
```

## React: export a data grid

A data grid already knows which columns and rows the user sees, and in what order. In the click handler, pass the TanStack table, the AG Grid `GridApi` or the MUI `apiRef` to `tanStackTableToSheet`, `agGridToSheet` or `muiDataGridToSheet`. See [Export a data grid](../data-grids/).

```tsx title="PeopleExport.tsx" check=false
import { getCoreRowModel, getSortedRowModel, useReactTable } from '@tanstack/react-table';
import type { ColumnDef } from '@tanstack/react-table';
import { ExcelWriter, downloadXlsx, tanStackTableToSheet } from 'excel-bridge';

interface Person {
  name: string;
  age: number;
}

const columns: ColumnDef<Person>[] = [
  { accessorKey: 'name', header: 'Name' },
  { accessorKey: 'age', header: 'Age' },
];

export function PeopleExport({ people }: { people: Person[] }) {
  const table = useReactTable({
    data: people,
    columns,
    getCoreRowModel: getCoreRowModel(),
    getSortedRowModel: getSortedRowModel(),
  });

  const handleClick = () => {
    const sheet = tanStackTableToSheet(table, { name: 'People' });
    downloadXlsx(new ExcelWriter().createWorkbook([sheet]), 'people');
  };

  return <button onClick={handleClick}>Download .xlsx</button>;
}
```

## Vue: read an upload

`ExcelReader.parseFromFile` takes the `File` from an `<input type="file">`. Set reader limits for files you did not make.

```vue title="UploadSheet.vue"
<script setup lang="ts">
import { ref } from 'vue';
import { ExcelReader, isExcelBridgeError, sheetToObjects } from 'excel-bridge';

const reader = new ExcelReader({ maxCells: 200_000, maxSheets: 20 });
const rows = ref<Record<string, unknown>[]>([]);
const failure = ref('');

async function onChange(event: Event) {
  const upload = (event.target as HTMLInputElement).files?.[0];
  if (!upload) return;
  try {
    const workbook = await reader.parseFromFile(upload);
    rows.value = sheetToObjects(workbook.sheets[0]);
    failure.value = '';
  } catch (error) {
    failure.value = isExcelBridgeError(error) ? error.code : 'Could not read the file';
  }
}
</script>

<template>
  <input type="file" accept=".xlsx" @change="onChange" />
  <p v-if="failure">{{ failure }}</p>
  <pre v-else>{{ rows }}</pre>
</template>
```

## A Web Worker for untrusted uploads

For public uploads, [Security](../../security/) recommends capping the upload size, lowering the reader limits and parsing in a worker that can be restarted. [`parseExcelInWorker`](../streaming/#read-and-write-in-a-web-worker) parses in a worker; the page caps the size and stops the worker when parsing takes too long.

```ts title="parse-upload.ts" run=false
import { sheetToObjects } from 'excel-bridge';
import { parseExcelInWorker, terminateExcelWorker } from 'excel-bridge/worker';

const MAX_UPLOAD_BYTES = 10 * 1024 * 1024;
const PARSE_TIMEOUT_MS = 15_000;

export async function parseUpload(upload: File) {
  if (upload.size > MAX_UPLOAD_BYTES) throw new Error('The upload is too large');
  const timer = setTimeout(terminateExcelWorker, PARSE_TIMEOUT_MS);
  try {
    const workbook = await parseExcelInWorker(upload, {
      maxCells: 200_000,
      maxPartBytes: 16 * 1024 * 1024,
      maxTotalBytes: 32 * 1024 * 1024,
      maxSheets: 10,
      fallback: false,
    });
    return sheetToObjects(workbook.sheets[0]);
  } finally {
    clearTimeout(timer);
  }
}
```

`fallback: false` keeps the upload off the page's thread: where a worker cannot start, the call rejects with an `UNSUPPORTED` error instead. When the timer fires, `terminateExcelWorker()` stops the worker and the call rejects, and the next upload starts a new worker. The upload is a `File`, so it reaches the worker without a copy. Check `url` on any hyperlink you read before you render it as a link.

## Node.js: stream an export to a file

`createExcelWorkbookStream` yields chunks as rows arrive, so a large export never sits in memory whole.

```ts title="export.ts"
import fs from 'node:fs';
import { createExcelWorkbookStream, objectsToStreamingSheet } from 'excel-bridge';

async function* loadOrders() {
  for (let id = 1; id <= 1_000; id++) yield { id, customer: `Customer ${id}`, total: id * 10 };
}

const sheet = objectsToStreamingSheet(
  loadOrders(),
  [
    { key: 'id', header: 'Order', width: 10 },
    { key: 'customer', header: 'Customer', width: 24 },
    { key: 'total', header: 'Total', width: 12 },
  ],
  { name: 'Orders', freezePane: { row: 1 }, headerStyle: { bold: true } }
);

const out = fs.createWriteStream('orders.xlsx');
for await (const chunk of createExcelWorkbookStream([sheet])) {
  out.write(chunk);
}
out.end();
```

The streaming writer sizes columns with `autoWidth` from the first rows only, and takes validations and conditional formats through `sheetRules()`. It does not support `charts`, `threadedComments`, `pivotTables`, `sharedStrings`, `transform` or a sheet `state`. See [Stream big exports](../streaming/).
