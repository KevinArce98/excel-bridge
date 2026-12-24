---
title: Migra desde SheetJS
description: Qué hacer cuando npm audit marca xlsx 0.18.5, la capa de compatibilidad excel-bridge/sheetjs y su codemod, equivalencias entre las llamadas de SheetJS (xlsx) y excel-bridge tarea por tarea, y qué funciones de SheetJS no tienen equivalente.
group: Migrar
groupOrder: 4
order: 2
---

# Migra desde SheetJS

SheetJS convierte entre muchos formatos de archivo a través de un único objeto de hoja, con las celdas como `ws["A1"]` y la configuración de la hoja en claves como `"!merges"` y `"!cols"`. excel-bridge maneja `.xlsx`, además de `.xls` antiguos y CSV con funciones aparte, y describe cada hoja como datos simples: filas de valores, estilos con `"<fila>-<columna>"` como clave y unos pocos campos hermanos.

Para conservar tu código de SheetJS, cambia su import a `excel-bridge/sheetjs`: consulta [Cambia el import y conserva el código](#cambia-el-import-y-conserva-el-codigo). Para pasar a la API de excel-bridge, sigue [Tarea por tarea](#tarea-por-tarea).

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

## Cambia el import y conserva el código

`excel-bridge/sheetjs` implementa la API de la Community Edition de SheetJS sobre excel-bridge: el mismo objeto de libro `{ SheetNames, Sheets }`, celdas con la dirección A1 como clave (`{ t, v, w, f, z }`), las claves `!ref`, `!merges`, `!cols`, `!rows` y `!autofilter`, y los mismos nombres de función. Apunta el import a esta entrada y el código que lee y escribe `.xlsx`, `.xls` y CSV sigue funcionando:

```ts title="report.ts"
import * as XLSX from 'excel-bridge/sheetjs';

const workbook = XLSX.readFile('sales.xlsx');
const rows = XLSX.utils.sheet_to_json<{ Name: string; Qty: number }>(
  workbook.Sheets[workbook.SheetNames[0]]
);

const copy = XLSX.utils.json_to_sheet(rows);
copy['!cols'] = [{ wch: 20 }, { wch: 10 }];
XLSX.utils.book_append_sheet(workbook, copy, 'Copy');
XLSX.writeFile(workbook, 'sales-copy.xlsx');
```

La exportación por defecto, `require('excel-bridge/sheetjs')` y los tipos de TypeScript (`WorkBook`, `WorkSheet`, `CellObject`, `Range` y los tipos de opciones) funcionan igual que con `xlsx`. La capa cubre:

- **Lectura.** `read(data, opts)` lee `.xlsx`, `.xls` de Excel 97-2003 y CSV, con `type` igual a `'array'`, `'buffer'`, `'base64'`, `'binary'`, `'string'` (texto CSV) o `'file'`, y las opciones `cellDates`, `cellFormula`, `cellText`, `cellHTML`, `cellNF`, `cellStyles` (para `!cols` y `!rows`), `sheetStubs`, `sheetRows`, `sheets`, `bookSheets`, `bookProps`, `dateNF`, `raw` y `xlfn`. `readFile(path)` lee un archivo en Node.js.
- **Escritura.** `write(wb, opts)` y `writeFile(wb, filename, opts)` aceptan `bookType` `'xlsx'`, `'xls'`, `'biff8'` o `'csv'`, y `write` devuelve el `type` que pidas: `'array'`, `'buffer'`, `'base64'`, `'binary'` o, para CSV, `'string'`. `writeFile` escribe el archivo en Node.js y lo descarga en el navegador. También funcionan `writeFileXLSX` y `writeXLSX`. Se escriben los valores, las fórmulas, los formatos de número (`z`), las celdas combinadas, el ancho de las columnas, el alto de las filas, las filas, columnas y hojas ocultas, los niveles de esquema, los autofiltros, los hipervínculos (`l`), los nombres definidos, los márgenes de página y el título, el autor y el asunto.
- **`utils`.** `aoa_to_sheet`, `json_to_sheet`, `sheet_add_aoa`, `sheet_add_json`, `sheet_to_json`, `sheet_to_csv`, `sheet_to_txt`, `sheet_to_html`, `sheet_to_formulae`, `table_to_sheet`, `table_to_book`, `book_new`, `book_append_sheet`, `book_set_sheet_visibility`, `encode_cell`, `decode_cell`, `encode_range`, `decode_range`, `encode_col`, `decode_col`, `encode_row`, `decode_row`, `format_cell`, `sheet_get_cell`, las funciones `cell_set_*` y `consts`, con las mismas opciones que en SheetJS.
- **`SSF`.** `SSF.format`, `SSF.is_date` y `SSF.parse_date_code`. El texto con formato, en `w` y en `SSF.format`, sale de [`formatCellValue`](../../api/#importar-y-exportar).

Las pruebas ejecutan estas funciones junto a SheetJS 0.20.3 (`@e965/xlsx`) sobre los archivos de `tests/fixtures` y sobre libros generados, y comparan las celdas y la salida de `sheet_to_json`, `sheet_to_csv` y `sheet_to_html`. También leen con SheetJS los archivos que escribe la capa y los comparan con los que escribe SheetJS a partir del mismo objeto de libro.

La capa está pensada para la compatibilidad, no para el tamaño: `utils` y la exportación por defecto son objetos únicos, así que un empaquetador los conserva enteros. Para incluir solo la parte que uses, o para añadir estilos, paneles inmovilizados y validación de datos, pasa a la API de excel-bridge del resto de esta página.

## Reescribe los imports con el codemod

El comando `excel-bridge` encuentra los imports de SheetJS en tu código. Sin `--write` solo informa:

```bash
npx excel-bridge migrate-sheetjs src
```

```text
src/export.ts
  1: 'xlsx' -> 'excel-bridge/sheetjs'
  24: warning: cell styles (.s) are ignored: style cells with ExcelWriter from excel-bridge

1 file, 1 import, 1 warning.
Dry run: no file was changed. Run again with --write to rewrite the imports.
```

Con `--write` reescribe a `excel-bridge/sheetjs` los imports de `xlsx`, `xlsx/xlsx.mjs`, `@e965/xlsx` y la compilación del CDN de SheetJS:

```bash
npx excel-bridge migrate-sheetjs src --write
```

Si no indicas rutas, usa la carpeta actual, y se salta `node_modules`, `dist`, `build`, `coverage`, `out` y las carpetas ocultas. En los archivos que importan SheetJS avisa de las API que la capa no cubre: `XLSX.stream`, los estilos de celda en `.s`, `cellStyles`, un `bookType` distinto de `xlsx`, `xls`, `biff8` o `csv`, nombres de archivo `.xlsb` y `.ods`, `CFB`, `writeFileAsync`, las hojas densas, los comentarios, las contraseñas, las páginas de códigos, `SSF.load`, `sheet_add_dom`, VBA, `!protect` y las fórmulas de matriz. Después instala excel-bridge, resuelve cada aviso, ejecuta tus pruebas y quita `xlsx`.

## Lo que no cubre la capa de compatibilidad

- **Otros formatos de archivo.** Lee `.xlsx`, CSV y `.xls` de Excel 97-2003, y escribe `.xlsx`, `.xls` y CSV. Un `.xls` se lee con [`parseXls`](../../guide/reading/#lee-un-archivo-xls-antiguo), así que da valores, fórmulas (`f`), fechas y diseño, pero no más estilos que los formatos de número. `bookType: 'xls'` o `'biff8'`, o un nombre de archivo que termina en `.xls`, escribe con [`createXlsBuffer`](../../guide/import-export/#escribe-un-archivo-xls-antiguo): valores, fórmulas, formatos de número, celdas combinadas, ancho de columnas, alto de filas, filas, columnas y hojas ocultas, niveles de esquema y nombres definidos, pero no autofiltros, hipervínculos, márgenes de página ni el título, el autor y el asunto. Una fórmula con una función posterior a Excel 2003 se escribe como su valor en caché. Un archivo cifrado o un `.xls` de Excel 5.0/95 lanza un `ExcelBridgeError` con código `UNSUPPORTED`. La capa no lee ni escribe `.xlsb`: usa [`parseXlsb`](../../guide/reading/#lee-un-archivo-xlsb) y [`createXlsbBuffer`](../../guide/import-export/#escribe-un-archivo-xlsb) desde la raíz del paquete. No lee ni escribe ODS, Numbers ni hojas de cálculo en HTML o XML; la raíz del paquete lee y escribe ODS con [`parseOds` y `createOdsBuffer`](../../guide/import-export/#lee-y-escribe-opendocument-ods).
- **Funciones que faltan.** No están `XLSX.stream`, `writeFileAsync`, `sheet_add_dom`, `CFB`, `SSF.load` ni la tabla de formatos de SSF.
- **Estilos y otros extras de celda.** Los estilos de celda en `.s`, una función de SheetJS Pro, se ignoran al escribir y no se leen. Los comentarios (`.c`) no se escriben. Una fórmula de matriz (`F`) se escribe como fórmula normal en su primera celda. No hay protección de hojas (`!protect`), macros VBA ni contraseñas.
- **Hojas densas.** No admite `dense: true` ni `!data`: las hojas siempre son objetos con la dirección A1 como clave.
- **Lectura.** `!ref` es el rango de las celdas que devuelve el lector, no el `<dimension>` del archivo. `sheetStubs` añade celdas vacías solo para las que tienen un estilo o una fórmula, o cierran una fila. El texto enriquecido se lee como texto plano, así que `h` contiene el texto escapado. En un libro con el sistema de 1904, los números de serie de fecha en `v` cuentan desde 1904 y `Workbook.WBProps.date1904` es `true`, como en SheetJS.
- **Escritura.** Se descartan los hipervínculos que no son `http`, `https`, `mailto` ni lugares del libro. El ancho de columna se limita a 255 caracteres y el alto de fila a 409,5 puntos. El archivo no tiene `<dimension>`, así que un lector ve el rango de las celdas, no `!ref`.
- **CSV.** Los bytes se leen como UTF-8, o UTF-16 con marca de orden de bytes, donde SheetJS los lee como Latin-1. `dateNF` no cambia qué texto se lee como fecha, y se ignora `codepage`.
- **Errores.** Los errores son `ExcelBridgeError` con un `code`. Compruébalos con `isExcelBridgeError`.
- **Formatos de número.** `formatCellValue` sigue a Excel donde SSF no lo hace: las mitades se redondean alejándose de cero (`-1234.5` con `0` muestra `-1235`), un valor negativo que se redondea a cero conserva el signo (`-0.00`), `[$-409]` no añade símbolo de moneda, los dígitos de más van al primer marcador (`000-00-0000`), `00.00E+00` conserva dos dígitos enteros, `am/pm` conserva sus mayúsculas o minúsculas, se descartan los caracteres de relleno `*` y una hora que se redondea a medianoche muestra `AM`.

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

- Los estilos y el texto de las fórmulas de un `.xlsb`, los estilos de un `.xls` que lees, las fórmulas de un `.xlsb` que escribes y las partes de un `.xls` que el escritor deja fuera (validación, formatos condicionales, hipervínculos, imágenes y notas). excel-bridge lee y escribe `.xlsx`, `.xlsb` (con [`parseXlsb`](../../guide/reading/#lee-un-archivo-xlsb) y [`createXlsbBuffer`](../../guide/import-export/#escribe-un-archivo-xlsb)) y `.ods` de OpenDocument (con [`parseOds` y `createOdsBuffer`](../../guide/import-export/#lee-y-escribe-opendocument-ods)), lee los valores, las fórmulas y el diseño de un `.xls` de Excel 97-2003 con [`parseXls`](../../guide/reading/#lee-un-archivo-xls-antiguo), escribe un `.xls` con [`createXlsBuffer`](../../guide/import-export/#escribe-un-archivo-xls-antiguo) y convierte CSV con [`sheetToCsv` y `csvToRows`](../../guide/import-export/).
- Crear tablas dinámicas con selecciones de filtros, campos calculados o grupos, y gráficos fuera de los siete tipos comunes. Los gráficos ([`chart()`](../../guide/charts/), que se leen con `readCharts()`), las imágenes ([`image()`](../../guide/images/), que se leen con `readImages()`), la configuración de impresión ([`pageSetup()`](../../guide/layout/#impresion)), las notas, las tablas de Excel y la protección de hojas ([`note()`, `table()` y `sheetProtection()`](../../guide/notes-tables/)), las tablas dinámicas sobre un rango y los comentarios encadenados ([`pivotTable()` y `threadedComment()`](../../guide/pivots-comments/)), el texto enriquecido y los bordes diagonales ([Da estilo a las celdas](../../guide/styling/)) sí están soportados.
- Editar un archivo más allá de los valores de celda y conservar todo lo demás. [`fillTemplate` y `patchWorkbook`](../../guide/templates/) conservan las demás partes, cambian valores de celda y repiten filas de plantilla; `Workbook` puede editar más y, con sus [partes opcionales](../../guide/workbook/#partes-opcionales), conserva los gráficos, las tablas dinámicas, los comentarios encadenados y la mayoría de lo que no modela.
- Leer un archivo muy grande con sus estilos. [`streamSheetRows`](../../guide/reading/#lee-un-archivo-grande-fila-por-fila) lee valores fila por fila desde bytes, un `Blob` o un stream de una sola pasada como `fs.createReadStream`.

## Por qué cambiar

- **Tamaño.** Escribir un archivo con `ExcelWriter` agrega 16.7 KB min+gzip a un paquete de navegador, frente a 95.8 KB de `utils` + `write` de SheetJS desde `xlsx@0.18.5` en npm. Leer con `ExcelReader` agrega 14.4 KB. Las compilaciones más recientes de SheetJS desde su CDN no se midieron. Consulta [Rendimiento y tamaño](../../performance/).
- **Estilos, paneles inmovilizados, formato condicional y un escritor de streaming** en el paquete con licencia MIT.
- **Una sola dependencia en tiempo de ejecución**, `fflate`, frente a las 7 que declara `xlsx@0.18.5`.
- **Versiones firmadas en npm.** Las versiones desde la 1.2.0 se publican con procedencia (provenance). `xlsx@0.18.5`, la última versión en npm, tiene avisos de seguridad conocidos.
- **Una API síncrona** para los bytes que ya tienes, y las mismas llamadas en el navegador, Node.js, Bun y Deno. El paquete empaquetado se somete a una prueba de humo en Node 22, Bun 1.x y Deno 2.x en CI. CI también ejecuta una prueba básica en Chromium sin interfaz.
