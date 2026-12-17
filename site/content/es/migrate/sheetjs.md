---
title: Migra desde SheetJS
description: Qué hacer cuando npm audit marca xlsx 0.18.5, equivalencias entre las llamadas de SheetJS (xlsx) y excel-bridge tarea por tarea, y qué funciones de SheetJS no tienen equivalente.
group: Migrar
groupOrder: 4
order: 2
---

# Migra desde SheetJS

SheetJS convierte entre muchos formatos de archivo a través de un único objeto de hoja, con las celdas como `ws["A1"]` y la configuración de la hoja en claves como `"!merges"` y `"!cols"`. excel-bridge maneja solo `.xlsx` y describe cada hoja como datos simples: filas de valores, estilos con `"<fila>-<columna>"` como clave y unos pocos campos hermanos.

Las llamadas de SheetJS de esta página provienen de la [documentación de SheetJS](https://docs.sheetjs.com/) y se aplican a la Community Edition.

## Si `npm audit` marca `xlsx`

`npm audit` informa dos avisos de severidad alta para `xlsx@0.18.5`, la última versión en npm (comprobado el 2026-12-17):

| Aviso | Problema | Corregido en |
| --- | --- | --- |
| [GHSA-4r6h-8v6p-xvw6](https://github.com/advisories/GHSA-4r6h-8v6p-xvw6) (CVE-2023-30533) | Contaminación de prototipos (prototype pollution) al leer un archivo manipulado | 0.19.3 |
| [GHSA-5pgg-2g8v-p4x9](https://github.com/advisories/GHSA-5pgg-2g8v-p4x9) (CVE-2024-22363) | Denegación de servicio por expresión regular (ReDoS) | 0.20.2 |

Ninguna de las versiones corregidas está en npm. SheetJS las publica en [su propio CDN](https://cdn.sheetjs.com/).

- **A quién afecta.** El aviso de contaminación de prototipos afecta a la lectura de archivos y dice que los flujos que solo exportan datos no están afectados. El aviso de ReDoS no dice qué llamadas están afectadas.
- **Para seguir con SheetJS,** instala la Community Edition desde su CDN. La última versión allí es la 0.20.3: `npm install https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`. `npm update` y Dependabot no actualizan una URL de tarball, así que sigue el sitio de SheetJS para ver las versiones nuevas.
- **Para cambiar a excel-bridge,** el resto de esta página da el equivalente de cada llamada de SheetJS. excel-bridge se publica en npm con procedencia (provenance) y tiene una sola dependencia en tiempo de ejecución. Su lector tiene [límites](../../guide/errors/) para archivos que no creaste tú, pero no está reforzado para archivos no confiables más allá de ellos. Consulta [Seguridad](../../security/).

## Instalación

```bash tab="npm"
npm install excel-bridge
```

```bash tab="pnpm"
pnpm add excel-bridge
```

El paquete `xlsx` en npm se detiene en la 0.18.5. SheetJS publica compilaciones más recientes de la Community Edition en su propio CDN. Mantén instalada la que uses hasta que nada la importe.

## Tarea por tarea

| Tarea | SheetJS | excel-bridge |
| --- | --- | --- |
| Crear un libro | `XLSX.utils.book_new()` | `new ExcelWriter()` para una exportación de una sola vez, o `Workbook.create()` para construirlo paso a paso |
| Agregar una hoja | `XLSX.utils.book_append_sheet(workbook, worksheet, 'Sales')` | Un `{ data, options: { name: 'Sales' } }` por hoja, o `wb.addSheet('Sales', rows)` |
| Asignar valores | `XLSX.utils.aoa_to_sheet(rows)`, `XLSX.utils.json_to_sheet(objects)` | Filas en `data`, o `objectsToSheet(objects, columns)` |
| Fuentes, rellenos y bordes | No están en la Community Edition; SheetJS Pro ofrece estilos de celda | `{ bold, fontName, fontSize, color, background, border }` en `styles` |
| Formatos de número | `worksheet['B2'].z = '0.00%'` | `{ numberFormat: '0.00%' }` |
| Combinar | `worksheet['!merges'] = [XLSX.utils.decode_range('A1:B2')]` | `mergeCells: ['A1:B2']` |
| Anchos de columna | `worksheet['!cols'] = [{ wch: 10 }]` | `options.columnWidths: [10]`, o `autoWidth: true` |
| Inmovilizar paneles | No está en la Community Edition; SheetJS Pro ofrece filas inmovilizadas | `options.freezePane: { row: 1 }` |
| Validación de datos | Ninguna API de la Community Edition en la documentación | `validations: [dataValidation.list('A2:A100', ['Open', 'Done'])]` |
| Formato condicional | SheetJS Pro | `conditionalFormats: [{ type: 'cellValue', range, operator, value, style }]` |
| Hipervínculos | `worksheet['A1'].l = { Target, Tooltip }` | Texto en `data`, más `hyperlinks: [hyperlink.url('A1', 'https://…', { tooltip })]` |
| Fórmulas | `{ t: 'n', v: 3, f: 'A1+A2' }` | `{ formula: 'A1+A2', result: 3 }` |
| Leer un archivo | `XLSX.read(data, opts)`, `XLSX.readFile(filename, opts)` | `new ExcelReader().parseFromBuffer(bytes)`; `await reader.parseFromFile(file)` en el navegador |
| Filas como objetos | `XLSX.utils.sheet_to_json(worksheet)` | `sheetToObjects(sheet)` |
| Exportar archivos grandes con streaming | SheetJS Pro | `createExcelWorkbookStream([{ name, rows }])` |
| Descargar en el navegador | `XLSX.writeFile(workbook, 'report.xlsx')` | `downloadXlsx(new ExcelWriter().createWorkbook(sheets), 'report')` |
| Enviar desde un servidor | `XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' })` | `createWorkbookBuffer(sheets)` devuelve un `Uint8Array`; `xlsxResponse(body, 'report')` devuelve una `Response` |

Ambas bibliotecas omiten el `=` inicial de una fórmula y ninguna calcula fórmulas. Una fórmula escrita sin valor se calcula cuando Excel abre el archivo.

## La misma exportación, de las dos formas

SheetJS, con sus llamadas documentadas:

```js title="sheetjs.js"
const XLSX = require('xlsx');

const worksheet = XLSX.utils.aoa_to_sheet([
  ['Product', 'Price'],
  ['Laptop', 999.99],
]);
worksheet['!cols'] = [{ wch: 20 }, { wch: 10 }];
worksheet['B2'].z = '#,##0.00';

const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, worksheet, 'Sales');
XLSX.writeFile(workbook, 'sales.xlsx');
```

excel-bridge:

```ts title="excel-bridge.ts"
import fs from 'node:fs';
import { ExcelWriter } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Product', 'Price'],
      ['Laptop', 999.99],
    ],
    styles: { '1-1': { numberFormat: '#,##0.00' } },
    options: { name: 'Sales', columnWidths: [20, 10] },
  },
]);

fs.writeFileSync('sales.xlsx', bytes);
```

## Lo que funciona distinto

- **Las celdas leídas tienen tipo.** Cada celda tiene un `type` (`'string'`, `'number'`, `'boolean'`, `'date'`, `'error'` o `'empty'`), y las fechas vuelven como `Date`. Consulta [Lee un libro](../../guide/reading/).
- **Las filas se indexan por posición.** `sheet.data[4]` es la fila 5, y las filas que faltan en el archivo son huecos en el arreglo.
- **Las cadenas siempre son texto.** Una cadena que empieza con `=` se escribe como texto; solo `{ formula }` escribe una fórmula. Consulta [Escribe valores y fórmulas](../../guide/values/).
- **Los escritores devuelven un `Uint8Array` simple, no un `Buffer`.** Express 4 necesita `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`.

## Lo que excel-bridge no hace

Quédate con SheetJS si dependes de alguno de estos puntos. La lista completa está en [Límites y alternativas](../../limitations/).

- ODS y los antiguos formatos `.xls` y `.xlsb`. excel-bridge lee y escribe `.xlsx`, y convierte CSV con [`sheetToCsv` y `csvToRows`](../../guide/import-export/).
- Crear gráficos, comentarios, tablas de Excel, tablas dinámicas y texto enriquecido. Las imágenes ([`image()`](../../guide/images/)) y la configuración de impresión ([`pageSetup()`](../../guide/layout/#impresion)) sí están soportadas.
- Editar un archivo más allá de los valores de celda y conservar todo lo demás. [`fillTemplate` y `patchWorkbook`](../../guide/templates/) conservan las demás partes, pero solo cambian valores de celda; `Workbook` puede editar más, pero descarta lo que no modela.
- Leer un archivo muy grande desde un stream de una sola pasada, o con sus estilos. [`streamSheetRows`](../../guide/reading/#lee-un-archivo-grande-fila-por-fila) lee valores fila por fila desde bytes o un `Blob`.

## Por qué cambiar

- **Tamaño.** Escribir un archivo con `ExcelWriter` agrega 14.6 KB min+gzip a un paquete de navegador, frente a 95.8 KB de `utils` + `write` de SheetJS desde `xlsx@0.18.5` en npm. Leer con `ExcelReader` agrega 11.9 KB. Las compilaciones más recientes de SheetJS desde su CDN no se midieron. Consulta [Rendimiento y tamaño](../../performance/).
- **Estilos, paneles inmovilizados, formato condicional y un escritor de streaming** en el paquete con licencia MIT.
- **Una sola dependencia en tiempo de ejecución**, `fflate`, frente a las 7 que declara `xlsx@0.18.5`.
- **Versiones firmadas en npm.** Las versiones desde la 1.2.0 se publican con procedencia (provenance). `xlsx@0.18.5`, la última versión en npm, tiene avisos de seguridad conocidos.
- **Una API síncrona** para los bytes que ya tienes, y las mismas llamadas en el navegador, Node.js, Bun y Deno. El paquete empaquetado se somete a una prueba de humo en Node 22, Bun 1.x y Deno 2.x en CI. CI también ejecuta una prueba básica en Chromium sin interfaz.
