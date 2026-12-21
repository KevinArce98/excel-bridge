---
title: Recetas por framework
description: Código de excel-bridge listo para copiar en Next.js, Express, Hono en Cloudflare Workers, React, una tabla de datos en React, Vue, un Web Worker y un script de Node.js.
group: Guía
groupOrder: 2
order: 10
---

# Recetas por framework

Cada receta es el código mínimo que funciona en un framework. Las llamadas son las mismas en todas partes; solo cambia la forma en que los bytes llegan al usuario.

Los fragmentos que importan un framework o usan JSX se muestran tal como se escriben para ese framework y no se comprueban con estos docs, porque el framework no está instalado aquí.

## Next.js App Router

Un route handler devuelve la `Response` de `xlsxResponse`. Pásale el stream y espera el primer fragmento, así que un nombre de hoja o un estilo incorrecto se rechaza antes de que exista la respuesta.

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

Los escritores devuelven un `Uint8Array` simple, no un `Buffer`. Express 4 envía un `Uint8Array` como JSON, así que envuélvelo con `Buffer.from` antes de `res.send`. Para una exportación grande, conecta el stream con `pipe`.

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

## Hono en Cloudflare Workers

Un handler de Hono puede devolver cualquier `Response`, así que `xlsxResponse` funciona tal cual. `ExcelWriter` mantiene todo el archivo en memoria; para exportaciones grandes en Workers, devuelve el stream como en la receta de Next.js.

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

[Exporta archivos grandes con streaming](../streaming/) incluye Cloudflare Workers entre los servidores de estilo fetch para los que está escrito `xlsxResponse`. CI no ejecuta excel-bridge en Workers; consulta [dónde se ha probado](../../limitations/#donde-se-ha-probado).

## React: un botón de descarga

`createWorkbook` devuelve un `Blob`, y `downloadXlsx` inicia la descarga. Construye el archivo en el handler del clic, para que nada se ejecute mientras el componente se renderiza.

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

## React: exporta una tabla de datos

Una tabla de datos ya sabe qué columnas y filas ve el usuario, y en qué orden. En el handler del clic, pasa la tabla de TanStack, el `GridApi` de AG Grid o el `apiRef` de MUI a `tanStackTableToSheet`, `agGridToSheet` o `muiDataGridToSheet`. Consulta [Exporta una tabla de datos](../data-grids/).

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

## Vue: lee un archivo subido

`ExcelReader.parseFromFile` recibe el `File` de un `<input type="file">`. Define límites del lector para los archivos que no creaste tú.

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

## Un Web Worker para cargas no confiables

Para cargas públicas, [Seguridad](../../security/) recomienda limitar el tamaño de la carga, bajar los límites del lector y analizar en un worker que se pueda reiniciar. [`parseExcelInWorker`](../streaming/#lee-y-escribe-en-un-web-worker) analiza en un worker; la página limita el tamaño y detiene el worker cuando el análisis tarda demasiado.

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

`fallback: false` mantiene la carga fuera del hilo de la página: donde no puede arrancar un worker, la llamada se rechaza con un error `UNSUPPORTED`. Cuando salta el temporizador, `terminateExcelWorker()` detiene el worker y la llamada se rechaza, y la siguiente carga arranca un worker nuevo. La carga es un `File`, así que llega al worker sin copia. Comprueba `url` en cualquier hipervínculo que leas antes de mostrarlo como enlace.

## Node.js: exporta con streaming a un archivo

`createExcelWorkbookStream` produce fragmentos a medida que llegan las filas, así que una exportación grande nunca está completa en memoria.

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

El escritor de streaming calcula los anchos con `autoWidth` solo a partir de las primeras filas, y recibe las validaciones y los formatos condicionales con `sheetRules()`. No admite `charts`, `threadedComments`, `pivotTables`, `sharedStrings`, `transform` ni un `state` de hoja. Consulta [Exporta archivos grandes con streaming](../streaming/).
