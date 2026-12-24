---
title: Migra desde write-excel-file
description: Equivalencias entre las llamadas de write-excel-file y excel-bridge, tarea por tarea, y dónde conviene cada biblioteca.
group: Migrar
groupOrder: 4
order: 3
---

# Migra desde write-excel-file

write-excel-file escribe una hoja a partir de filas de celdas, donde una celda puede ser un objeto que lleva su propio estilo. excel-bridge también recibe filas de valores, pero guarda los estilos junto a los datos, con `"<fila>-<columna>"` como clave, y además de escribir archivos también los lee.

Las llamadas de write-excel-file de esta página provienen del [README de write-excel-file](https://github.com/catamphetamine/write-excel-file#readme) y usan la API 4.x.

## Instalación

```bash tab="npm"
npm install excel-bridge
```

```bash tab="pnpm"
pnpm add excel-bridge
```

Si lees archivos con read-excel-file, excel-bridge puede reemplazar a ambos. Mantén cada paquete instalado hasta que nada lo importe.

## Tarea por tarea

| Tarea | write-excel-file | excel-bridge |
| --- | --- | --- |
| Importar | `write-excel-file/node`, `write-excel-file/browser` o `write-excel-file/universal` | Un solo punto de entrada, `excel-bridge`, para el navegador y Node.js |
| Crear un libro | `writeExcelFile(sheetData)` | `new ExcelWriter().createWorkbookBuffer(sheets)` |
| Varias hojas | `writeExcelFile([{ data, sheet: 'Sheet 1' }, …])` | `[{ data, options: { name: 'Sheet 1' } }, …]` |
| Asignar valores | Filas de valores o celdas `{ value, type }` | Filas de valores en `data` |
| Filas a partir de objetos | `writeExcelFile(objects, { columns })` con `header` y `cell(object)` por columna | `objectsToSheet(objects, columns)` con `key` y `header` por columna |
| Fuentes y rellenos | `{ value, fontWeight: 'bold', textColor, backgroundColor }` | `{ bold: true, color, background }` en `styles` |
| Bordes | `{ borderStyle, borderColor }` | `{ border: { style: 'thin', color: '#CCCCCC' } }`, o una entrada por lado |
| Formatos de número | `{ value, format: '#,##0.00' }`, y `dateFormat` para las fechas | `{ numberFormat: '#,##0.00' }` |
| Alineación y ajuste de texto | `{ align: 'center', wrap: true }` | `{ align: 'center', wrapText: true }` |
| Combinar | `{ value, columnSpan: 2, rowSpan: 2 }` | `mergeCells: ['A1:B2']` |
| Anchos de columna | `{ columns: [{ width: 20 }] }` | `options.columnWidths: [20]`, o `autoWidth: true` |
| Inmovilizar paneles | `stickyRowsCount: 1`, `stickyColumnsCount: 1` | `options.freezePane: { row: 1, col: 1 }` |
| Validación de datos | Un paquete de funciones de terceros | `validations: [dataValidation.list('A2:A100', ['Open', 'Done'])]` |
| Formato condicional | La opción `conditionalFormatting` | `conditionalFormats: [{ type: 'cellValue', range, operator, value, style }]` |
| Hipervínculos | Su README no los cubre | `hyperlinks: [hyperlink.url('A2', 'https://…')]` |
| Fórmulas | `{ type: 'Formula', value: '=AVERAGE(A1:A10)' }` | `{ formula: 'AVERAGE(A1:A10)' }` |
| Leer un archivo | read-excel-file, un paquete aparte | `new ExcelReader().parseFromBuffer(bytes)`; `await reader.parseFromFile(file)` en el navegador |
| Exportar archivos grandes con streaming | `await writeExcelFile(sheetData).toStream()` | `createExcelWorkbookStream([{ name, rows }])`, con filas de cualquier iterable |
| Descargar en el navegador | `await writeExcelFile(sheetData).toFile('file.xlsx')` desde `write-excel-file/browser` | `downloadXlsx(new ExcelWriter().createWorkbook(sheets), 'file')` |
| Enviar desde un servidor | `await writeExcelFile(sheetData).toBuffer()` | `createWorkbookBuffer(sheets)` devuelve un `Uint8Array`; `xlsxResponse(body, 'report')` devuelve una `Response` |

## La misma exportación, de las dos formas

write-excel-file, con sus llamadas documentadas:

```js title="write-excel-file.js"
import writeExcelFile from 'write-excel-file/node';

const sheetData = [
  [{ value: 'Product', fontWeight: 'bold' }, { value: 'Price', fontWeight: 'bold' }],
  ['Laptop', { value: 999.99, format: '#,##0.00' }],
];

await writeExcelFile(sheetData, { columns: [{ width: 20 }, { width: 10 }], stickyRowsCount: 1 }).toFile('sales.xlsx');
```

excel-bridge:

```ts title="excel-bridge.ts"
import fs from 'node:fs';
import { ExcelWriter } from 'excel-bridge';

const bold = { bold: true };

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Product', 'Price'],
      ['Laptop', 999.99],
    ],
    styles: { '0-0': bold, '0-1': bold, '1-1': { numberFormat: '#,##0.00' } },
    options: { name: 'Sales', columnWidths: [20, 10], freezePane: { row: 1 } },
  },
]);

fs.writeFileSync('sales.xlsx', bytes);
```

## Lo que funciona distinto

- **La escritura es síncrona.** `createWorkbookBuffer` y `createWorkbook` devuelven los bytes o el `Blob` directamente, sin `await`.
- **Los estilos van junto a los datos.** Una celda en `data` es solo un valor, y su estilo vive en `styles` bajo `"<fila>-<columna>"` con índices desde cero. Consulta [Da estilo a las celdas](../../guide/styling/).
- **Las fechas no necesitan formato.** Una celda `Date` recibe el formato de fecha corta integrado, a menos que su estilo tenga un `numberFormat` de fecha.
- **Los escritores devuelven un `Uint8Array` simple, no un `Buffer`.** Express 4 necesita `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`.

## Lo que excel-bridge no hace

La lista completa está en [Límites y alternativas](../../limitations/). Quédate con write-excel-file, o elige otra biblioteca, si dependes de alguno de estos puntos:

- Crear tablas dinámicas con selecciones de filtros, campos calculados o grupos, y gráficos fuera de los siete tipos comunes. Los gráficos ([`chart()`](../../guide/charts/)), las imágenes ([`image()`](../../guide/images/)), la configuración de impresión ([`pageSetup()`](../../guide/layout/#impresion)), las notas, las tablas de Excel y la protección de hojas ([`note()`, `table()` y `sheetProtection()`](../../guide/notes-tables/)), las tablas dinámicas sobre un rango y los comentarios encadenados ([`pivotTable()` y `threadedComment()`](../../guide/pivots-comments/)), el texto enriquecido y los bordes diagonales ([Da estilo a las celdas](../../guide/styling/)) sí están soportados. Para modificar el XML generado para cualquier otra cosa, usa la opción [`transform`](../../guide/notes-tables/#cambia-el-paquete-antes-de-comprimirlo) del escritor.
- Escribir el antiguo formato `.xls`, o fórmulas en un `.xlsb`: [`createXlsbBuffer`](../../guide/import-export/#escribe-un-archivo-xlsb) escribe un `.xlsb` con valores, diseño y estilos de celda, y guarda cada fórmula como su resultado en caché, y [`createOdsBuffer`](../../guide/import-export/#lee-y-escribe-opendocument-ods) escribe `.ods` de OpenDocument. El CSV lo cubren [`sheetToCsv` y `csvToRows`](../../guide/import-export/), y las importaciones validadas con un esquema, `readSheetWithSchema`.

## Por qué cambiar

- **Lectura y escritura en un solo paquete.** `ExcelReader` lee celdas con tipo, estilos, combinaciones y diseño, y `Workbook` carga un archivo, lo edita y lo guarda.
- **Tamaño.** Escribir con `ExcelWriter` agrega 16.7 KB min+gzip a un paquete de navegador, frente a 19.8 KB de `write-excel-file/universal`. Leer con `ExcelReader` agrega 14.4 KB. Consulta [Rendimiento y tamaño](../../performance/).
- **Validación de datos, hipervínculos, autofiltros y un escritor de streaming** que toma las filas de cualquier iterable síncrono o asíncrono.
- **Una sola dependencia en tiempo de ejecución**, `fflate`, y compilaciones ESM y CommonJS con tree-shaking y tipos para cada exportación.
- **Versiones firmadas.** Las versiones desde la 1.2.0 se publican en npm con procedencia (provenance).
- **Las mismas llamadas en el navegador, Node.js, Bun y Deno.** El paquete empaquetado se somete a una prueba de humo en Node 22, Bun 1.x y Deno 2.x en CI. CI también ejecuta una prueba básica en Chromium sin interfaz.
