---
title: Migra desde ExcelJS
description: Equivalencias entre las llamadas de ExcelJS y excel-bridge, tarea por tarea, y qué funciones de ExcelJS no tienen equivalente.
group: Migrar
groupOrder: 4
order: 1
---

# Migra desde ExcelJS

ExcelJS construye un libro modificando las celdas una por una. excel-bridge describe cada hoja como datos simples: filas de valores, estilos con `"<fila>-<columna>"` como clave y unos pocos campos hermanos. La mayoría de las exportaciones se acortan, y lo que ExcelJS hace y excel-bridge no se enumera abajo, para que decidas antes de empezar.

Las llamadas de ExcelJS de esta página provienen del [README de ExcelJS](https://github.com/exceljs/exceljs#readme).

## Instalación

```bash tab="npm"
npm install excel-bridge
```

```bash tab="pnpm"
pnpm add excel-bridge
```

Mantén `exceljs` instalado hasta que nada lo importe, y luego elimínalo.

## Tarea por tarea

| Tarea | ExcelJS | excel-bridge |
| --- | --- | --- |
| Crear un libro | `new ExcelJS.Workbook()` | `new ExcelWriter()` para una exportación de una sola vez, o `Workbook.create()` para construirlo paso a paso |
| Agregar una hoja | `workbook.addWorksheet('Sales')` | Un `{ data, options: { name: 'Sales' } }` por hoja, o `wb.addSheet('Sales', rows)` |
| Asignar valores | `worksheet.getCell('B5').value = 'Hello'`, `worksheet.addRow([3, 'Sam', new Date()])` | Filas en `data`, o `wb.setCellValue('Sales', 4, 1, 'Hello')` con índices desde cero |
| Fuente | `cell.font = { name, size, bold, underline }` | `{ fontName, fontSize, bold, italic, underline, color }` en `styles` |
| Relleno | `cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb } }` | `{ background: '#F08080' }` |
| Bordes | `cell.border = { top: { style: 'thin' }, … }` | `{ border: 'thin' }` o `{ border: { top: 'thin', bottom: { style: 'double', color: '#CC0000' } } }` |
| Formatos de número | `cell.numFmt = '0.00%'` | `{ numberFormat: '0.00%' }` |
| Combinar | `worksheet.mergeCells('A4:B5')` | `mergeCells: ['A4:B5']` |
| Insertar, eliminar o copiar filas | `worksheet.insertRows(5, rows)`, `worksheet.spliceRows(5, 2)`, `worksheet.duplicateRow(5, 3, true)` | `wb.insertRows('Sales', 4, 2)`, `wb.deleteRows('Sales', 4, 2)`, `wb.duplicateRow('Sales', 4, 3)`; en una plantilla, `fillTemplate(bytes, data, { insertRows: true })` |
| Anchos de columna | `{ header, key, width }` en `columns`, o `worksheet.getColumn(3).width = 15` | `options.columnWidths: [10, 24, 15]`, o `autoWidth: true` |
| Inmovilizar paneles | `worksheet.views = [{ state: 'frozen', xSplit: 2, ySplit: 3 }]` | `options.freezePane: { row: 3, col: 2 }` |
| Validación de datos | `cell.dataValidation = { type: 'list', formulae: ['"One,Two"'] }` | `validations: [dataValidation.list('A2:A100', ['One', 'Two'])]` |
| Formato condicional | `worksheet.addConditionalFormatting({ ref, rules })` | `conditionalFormats: [{ type: 'expression', range, formula, style }]` |
| Hipervínculos | `cell.value = { text, hyperlink }` | Texto en `data`, más `hyperlinks: [hyperlink.url('A2', 'https://…')]` |
| Texto enriquecido | `cell.value = { richText: [{ font: { bold: true }, text: 'Hi' }] }` | `{ richText: [{ text: 'Hi', bold: true }] }` en `data`, con los campos de fuente en el tramo |
| Notas | `cell.note = 'Check this'` | `notes: [note('B2', 'Check this')]` |
| Tablas | `worksheet.addTable({ name, ref, columns, rows })` | Las filas en `data`, más `tables: [table('A1:C10', { name })]` |
| Proteger una hoja | `await worksheet.protect('password', options)` | `options.protection: sheetProtection({ password, ...options })` |
| Fórmulas | `{ formula: 'A1+A2', result: 7 }` | La misma forma: `{ formula: 'A1+A2', result: 7 }` |
| Leer un archivo | `await workbook.xlsx.load(data)`, `await workbook.xlsx.readFile(filename)` | `new ExcelReader().parseFromBuffer(bytes)`, síncrono; `await reader.parseFromFile(file)` en el navegador |
| Exportar archivos grandes con streaming | `new ExcelJS.stream.xlsx.WorkbookWriter({ filename })`, `row.commit()`, `await workbook.commit()` | `createExcelWorkbookStream([{ name, rows }])`, con filas de cualquier iterable |
| Leer archivos grandes fila por fila | `new ExcelJS.stream.xlsx.WorkbookReader(filename)`, y luego `for await` sobre sus hojas y filas | `for await (const row of streamSheetRows(fs.createReadStream(path), { sheet }))`, o pasa un `Blob`. Consulta [Lee un archivo grande fila por fila](../../guide/reading/#lee-un-archivo-grande-fila-por-fila) |
| Descargar en el navegador | `await workbook.xlsx.writeBuffer()`, y luego tu propio `Blob` y enlace | `downloadXlsx(new ExcelWriter().createWorkbook(sheets), 'report')` |
| Enviar desde un servidor | `await workbook.xlsx.writeBuffer()` | `createWorkbookBuffer(sheets)` devuelve un `Uint8Array`; `xlsxResponse(body, 'report')` devuelve una `Response` |

Los índices difieren: en ExcelJS las filas y columnas empiezan en 1, y en excel-bridge los índices empiezan en 0. Los rangos como `'A4:B5'` son iguales en ambos.

## El mismo informe, de las dos formas

ExcelJS, con sus llamadas documentadas:

```js title="exceljs.js"
const ExcelJS = require('exceljs');

const workbook = new ExcelJS.Workbook();
const worksheet = workbook.addWorksheet('Sales');
worksheet.addRow(['Product', 'Price', 'Qty', 'Total']);
worksheet.addRow(['Laptop', 999.99, 5, { formula: 'B2*C2', result: 4999.95 }]);
worksheet.getRow(1).font = { bold: true };
worksheet.getCell('B2').numFmt = '#,##0.00';
worksheet.views = [{ state: 'frozen', ySplit: 1 }];
await workbook.xlsx.writeFile('sales.xlsx');
```

excel-bridge:

```ts title="excel-bridge.ts"
import fs from 'node:fs';
import { ExcelWriter } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const bold = { bold: true };

const sales: ExcelData = {
  data: [
    ['Product', 'Price', 'Qty', 'Total'],
    ['Laptop', 999.99, 5, { formula: 'B2*C2', result: 4999.95 }],
  ],
  styles: { '0-0': bold, '0-1': bold, '0-2': bold, '0-3': bold, '1-1': { numberFormat: '#,##0.00' } },
  options: { name: 'Sales', freezePane: { row: 1 } },
};

fs.writeFileSync('sales.xlsx', new ExcelWriter().createWorkbookBuffer([sales]));
```

No hay estilos a nivel de fila: dale a cada celda su estilo, que es fácil de construir a partir de los datos. Consulta [Da estilo a las celdas](../../guide/styling/).

## Lo que funciona distinto

- **La escritura es síncrona.** `createWorkbookBuffer` y `createWorkbook` devuelven los bytes o el `Blob` directamente. Solo el escritor de streaming y `parseFromFile` son asíncronos.
- **Los colores son cadenas hexadecimales.** `'#4472C4'`, `'4472C4'` o `'#FF4472C4'`, no `{ argb }`. Un nombre como `red` lanza un error.
- **Una cadena siempre es texto.** Una cadena simple que empieza con `=` se escribe como texto. Escribe las fórmulas como `{ formula }`, la misma forma que usa ExcelJS. Consulta [Escribe valores y fórmulas](../../guide/values/).
- **Los escritores devuelven un `Uint8Array` simple, no un `Buffer`.** Express 4 necesita `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`.
- **Las celdas leídas llevan un `type`.** Comprueba `cell.type` y TypeScript acota `cell.value`. Consulta [Lee un libro](../../guide/reading/).
- **La protección de hojas guarda el hash heredado de 16 bits de Excel**, mientras que ExcelJS 4.4.0 escribe un hash SHA-512 con sal. Ninguno de los dos es cifrado. Consulta [Protege una hoja](../../guide/notes-tables/#protege-una-hoja).

## Lo que excel-bridge no hace

Quédate con ExcelJS si dependes de alguno de estos puntos. La lista completa está en [Límites y alternativas](../../limitations/).

- Crear tablas dinámicas con selecciones de filtros, campos calculados o grupos, y gráficos fuera de los siete tipos comunes. Los gráficos ([`chart()`](../../guide/charts/), que se leen con `readCharts()`), las imágenes ([`image()`](../../guide/images/), que se leen con `readImages()`), la configuración de impresión ([`pageSetup()`](../../guide/layout/#impresion)), las notas, las tablas de Excel y la protección de hojas ([`note()`, `table()` y `sheetProtection()`](../../guide/notes-tables/)), las tablas dinámicas sobre un rango y los comentarios encadenados ([`pivotTable()` y `threadedComment()`](../../guide/pivots-comments/)), el texto enriquecido y los bordes diagonales ([Da estilo a las celdas](../../guide/styling/)) sí están soportados.
- Editar un archivo más allá de los valores de celda y conservar todo lo demás. [`fillTemplate` y `patchWorkbook`](../../guide/templates/) conservan gráficos y macros, cambian valores de celda y repiten filas de plantilla; `Workbook` puede editar más y, con sus [partes opcionales](../../guide/workbook/#partes-opcionales), conserva los gráficos, las tablas dinámicas, los comentarios encadenados y la mayoría de lo que no modela.
- Leer un archivo muy grande con sus estilos. [`streamSheetRows`](../../guide/reading/#lee-un-archivo-grande-fila-por-fila) lee valores fila por fila desde bytes, un `Blob` o un stream de una sola pasada como `fs.createReadStream`.
- Los criterios de filtro y el estado de ordenación, y los mensajes de entrada y de error de una regla de validación de datos.
- El escritor de streaming recibe las validaciones y los formatos condicionales con [`sheetRules()`](../../guide/streaming/#notas-tablas-y-reglas-en-un-stream), con sus rangos fijados antes de la primera fila. No admite gráficos, tablas dinámicas, comentarios en hilo ni un `state` de hoja.

## Por qué cambiar

- **Tamaño.** Escribir un archivo con `ExcelWriter` agrega 16.7 KB min+gzip a un paquete de navegador, frente a 272.1 KB de la compilación predeterminada de ExcelJS para navegador, que no admite tree-shaking. Leer con `ExcelReader` agrega 14.4 KB. Consulta [Rendimiento y tamaño](../../performance/) para ver el método.
- **Una sola dependencia en tiempo de ejecución**, `fflate`, frente a las 9 que declara `exceljs@4.4.0`.
- **Compilaciones ESM y CommonJS con tree-shaking**, con tipos para cada exportación.
- **Versiones firmadas.** Las versiones desde la 1.2.0 se publican en npm con procedencia (provenance).
- **Una API síncrona** para los bytes que ya tienes, y las mismas llamadas en el navegador, Node.js, Bun y Deno. El paquete empaquetado se somete a una prueba de humo en Node 22, Bun 1.x y Deno 2.x en CI. CI también ejecuta una prueba básica en Chromium sin interfaz.
