---
title: Exporta archivos grandes con streaming
description: Escribe archivos de un millón de filas sin mantenerlos en memoria y envíalos a un navegador, a un handler de Express o a un servidor de estilo fetch.
group: Guía
groupOrder: 2
order: 8
---

# Exporta archivos grandes con streaming

Para exportaciones demasiado grandes para mantenerlas en memoria, `createExcelWorkbookStream` produce el `.xlsx` en fragmentos `Uint8Array`. Las filas provienen de un iterable síncrono o asíncrono, así que nunca están todas en memoria a la vez.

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

Envía los fragmentos directamente al disco, o recógelos con `streamToBuffer` cuando aún necesites un solo buffer. El ejemplo genera 1,000 filas. Cambia el bucle a `1_000_000` para un millón: las filas se producen una a la vez.

El stream comprime con el `CompressionStream` del entorno, así que necesita Node.js 22.13, Chrome o Edge 103, Firefox 113 o Safari 16.4, o versiones posteriores, o una versión actual de Bun o Deno. En otros entornos lanza un `ExcelBridgeError` con el código `UNSUPPORTED` antes de leer una fila, y `ExcelWriter` sigue funcionando.

## Qué admite una hoja de streaming

Un `StreamingSheetInput` acepta `name`, `rows`, `styles`, `freezePane`, `columnWidths`, `rowHeights`, `hiddenRows`, `hiddenColumns`, `rowOutlineLevels`, `columnOutlineLevels`, `view`, `pageSetup`, `protection`, `mergeCells`, `autoFilter`, `hyperlinks`, `images`, `notes`, `tables` y `rules`. Las filas pueden contener texto enriquecido. Pasa desde el principio el rango final del filtro, los vínculos, las imágenes, las notas y las reglas: se validan, y el rango se escribe en la parte del libro, antes de la primera fila. Crea `view` con `sheetView()`, `pageSetup` con `pageSetup()`, `protection` con `sheetProtection()` y `rules` con `sheetRules()`. `definedNames([...])` y `protection: workbookProtection(...)` van en las opciones del stream, como con `ExcelWriter`.

`autoWidth: true` calcula los anchos de columna a partir de las primeras `autoWidthRows` filas (1,000 por defecto), que el stream guarda en memoria antes de escribirlas. Los `columnWidths` explícitos prevalecen.

No admite `charts`, `threadedComments`, `pivotTables`, `sharedStrings`, `transform` ni un `state` de hoja. Usa `ExcelWriter` o `Workbook` cuando los necesites.

Para enviar por streaming una lista de objetos con una fila de encabezado, consulta [Filas como objetos](../objects/).

## Notas, tablas y reglas en un stream

Una hoja de streaming acepta las mismas notas, tablas de Excel, validaciones y formatos condicionales que `ExcelWriter`. Una tabla puede omitir su fila final, porque el stream solo la conoce cuando ya escribió las filas.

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
    notes: [note('D1', 'Importes en EUR')],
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

- **Un rango abierto**, como `A1:D`, termina en la última fila que se envió. Con `totalsRow`, el stream escribe la fila de totales debajo de esa fila. Un rango con fila final, como `A1:D500`, funciona igual que con `ExcelWriter`: las celdas vacías de su fila de totales reciben las fórmulas `SUBTOTAL` o las etiquetas cuando pasa esa fila, o en una fila que se agrega después de la última cuando las filas terminan antes.
- **El encabezado se comprueba cuando pasa su fila.** Una celda del encabezado vacía, que no es texto o repetida detiene el stream en esa fila con un error `INVALID_INPUT`. Dos tablas con el mismo nombre, o una tabla que se superpone con celdas combinadas o con el `autoFilter`, rechazan el stream antes de su primer fragmento; una tabla abierta que crece hasta unas celdas combinadas lo rechaza después de la última fila.
- **`sheetRules({ validations, conditionalFormats })`** acepta las reglas que `ExcelWriter` recibe en `validations` y `conditionalFormats`, y las comprueba donde la llamas. Sus rangos se fijan desde el principio, así que para cubrir todas las filas usa la última fila de la hoja, 1048576. Las reglas van después de las filas en una hoja, así que el stream las escribe al final. Pasan por un helper para que un stream sin reglas no cargue con su código.
- **La memoria se mantiene estable.** Las notas se pasan desde el principio; el stream guarda el encabezado de cada tabla y escribe las partes de notas y tablas después de la hoja, así que nada crece con las filas.

## Enviar un archivo al navegador

`downloadXlsx(data, filename?)` inicia una descarga a partir de un `Blob` o un `Uint8Array`. Solo funciona donde hay un `document`, y en otros entornos lanza un error `UNSUPPORTED`. No se toca nada al importar el paquete.

```ts title="download.ts" run=false
import { ExcelWriter, downloadXlsx } from 'excel-bridge';

const sheet = { data: [['Product', 'Price'], ['Laptop', 999.99]] };

document.querySelector('button')!.addEventListener('click', () => {
  downloadXlsx(new ExcelWriter().createWorkbook([sheet]), 'Sales 2024');
});
```

El nombre del archivo se hace seguro por ti: los separadores de ruta, `: * ? " < > |` y los caracteres de control se convierten en `_` (una secuencia se convierte en un solo `_`), y `.xlsx` se agrega una sola vez.

## Enviar un archivo desde un servidor

Para servidores de estilo fetch (Cloudflare Workers, Deno, Bun, route handlers de Next.js, Hono), `xlsxResponse(body, filename?, init?)` devuelve una `Response` con el `Content-Type` correcto y un `Content-Disposition` que maneja nombres con caracteres no ASCII. Pásale el stream y espera el primer fragmento, así que todo lo que el escritor comprueba de antemano, como los nombres de hoja y los estilos, se rechaza antes de que exista la respuesta y aún puedes responder con un código de estado de error.

```ts title="route-handler.ts" run=false
import { createExcelWorkbookStream, xlsxResponse } from 'excel-bridge';

declare function loadRows(): AsyncIterable<(string | number)[]>;

export async function GET() {
  return xlsxResponse(createExcelWorkbookStream([{ name: 'Data', rows: loadRows() }]), 'report');
}
```

> [!NOTE]
> Una vez que la respuesta ha comenzado, un fallo al leer filas posteriores no puede cambiar el código de estado. El cuerpo falla y el cliente ve una descarga interrumpida.

`toReadableStream(chunks)` convierte cualquier iterable asíncrono de `Uint8Array` en un `ReadableStream`, por si construyes tú la `Response`.

### Express y Node puro

El escritor de streaming produce fragmentos `Uint8Array`, que `Readable.from` acepta.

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
> Los escritores devuelven un `Uint8Array` simple, no un `Buffer`. Con un buffer en Express 4, usa `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`, porque Express 4 envía un `Uint8Array` como JSON.

## Lee y escribe en un Web Worker

`ExcelReader` y `ExcelWriter` son síncronos, así que un archivo grande bloquea la página mientras se lee o se escribe. La entrada `excel-bridge/worker` los ejecuta en un Web Worker y te devuelve una promesa.

```ts title="worker.ts"
import { createWorkbookInWorker, parseExcelInWorker } from 'excel-bridge/worker';

const workbook = await parseExcelInWorker(file, { maxCells: 1_000_000 });
console.log(workbook.sheets[0].name);

const bytes = await createWorkbookInWorker([{ data: [['Name', 'Qty'], ['Pen', 2]] }]);
console.log(bytes.length);
```

- **`parseExcelInWorker(input, options?)`** acepta un `Blob` o `File`, un `Uint8Array` o un `ArrayBuffer` y se resuelve con el `ParsedWorkbook` que devuelve `parseExcel`. Las opciones son las `ExcelReaderOptions`; `readImages()`, `readNotes()`, `readTables()` y `readProtection()` se envían como indicadores y se vuelven a crear en el worker.
- **`createWorkbookInWorker(sheets, options?)`** acepta el `ExcelData[]` que acepta `ExcelWriter` y se resuelve con los bytes. Las hojas creadas con `image()`, `note()`, `table()`, `sheetView()`, `pageSetup()`, `sheetProtection()`, `definedNames()` y `workbookProtection()` funcionan tal cual. `transform` es una función, que no se puede enviar a un worker, así que lanza un error `INVALID_INPUT`.
- **Sin copias cuando se pueden evitar.** Un `Blob` se envía tal cual. Los bytes se copian, salvo que pases `transfer: true`, que entrega el buffer al worker y deja el tuyo vacío. El archivo escrito y las imágenes que lees vuelven sin copia.
- **Sin configurar el bundler.** El código del worker forma parte de la entrada y arranca desde una URL `blob:`. La primera llamada arranca un worker para leer y otro para escribir, y las siguientes los reutilizan. `terminateExcelWorker()` los detiene y rechaza las llamadas que estaban ejecutando; la siguiente llamada arranca otros nuevos.
- **Donde no hay `Worker`**, como en Node.js, o cuando el navegador se niega a arrancarlo, el trabajo se hace en el hilo actual. Pasa `fallback: false` para recibir un error `UNSUPPORTED` en su lugar. Si un worker se detiene con un error, las llamadas que estaba ejecutando pasan al hilo actual de la misma forma, y la siguiente llamada arranca un worker nuevo.
- **En Deno**, un worker inactivo mantiene vivo el proceso. Llama a `terminateExcelWorker()` cuando termines.

### Con una Content-Security-Policy

Arrancar un worker desde una URL `blob:` requiere `blob:` en `worker-src`, o en la directiva a la que recurre (`child-src`, `script-src` y luego `default-src`). Si tu política no puede permitirlo, sirve el archivo del worker desde tu propio origen y pasa su URL como `workerUrl`. `excel-bridge/worker-script` es ese archivo, `dist/worker/excel-bridge.worker.js`: un solo worker que lee y escribe.

```ts title="worker-url.ts" check=false run=false
import workerUrl from 'excel-bridge/worker-script?url';
import { parseExcelInWorker } from 'excel-bridge/worker';

declare const upload: File;

const workbook = await parseExcelInWorker(upload, { workerUrl });
```

El import con `?url` es la forma en que Vite da la URL de un archivo. Con otro bundler, copia el archivo a tu carpeta pública y pasa su ruta, como `'/excel-bridge.worker.js'`. Las dos funciones comparten el worker cuando reciben el mismo `workerUrl`.
