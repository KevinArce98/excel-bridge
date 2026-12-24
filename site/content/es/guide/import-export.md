---
title: Importa y exporta
description: Valida una hoja importada contra un esquema con tipos y una lista de errores fila por fila, convierte una tabla HTML en una hoja, lee y escribe CSV, lee y escribe hojas de cálculo OpenDocument (.ods), y escribe archivos .xlsb y .xls antiguos de Excel 97-2003.
group: Guía
groupOrder: 2
order: 6.5
---

# Importa y exporta

Ayudas para los datos que entran y salen alrededor de un libro. Cada una es su propia exportación, así que importar solo `ExcelWriter` o `ExcelReader` no las incluye.

## Valida una importación

`readSheetWithSchema(sheet, schema, options?)` lee una hoja como [`sheetToObjects`](../objects/), y luego comprueba y convierte cada celda según un esquema. Devuelve `{ rows, errors }`: las filas que pasaron, y un error por cada celda que no.

```ts title="read-with-schema.ts"
import fs from 'node:fs';
import { ExcelReader, readSheetWithSchema } from 'excel-bridge';

const sheet = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx')).sheets[0];

const { rows, errors } = readSheetWithSchema(sheet, {
  name: { column: 'Name', type: 'string', required: true },
  qty: { column: 'Qty', type: 'integer', required: true, validate: qty => (qty > 0 ? undefined : 'debe ser mayor que 0') },
  unit: { column: 'Unit', type: 'string', oneOf: ['kg', 'box'] },
});

for (const row of rows) console.log(row.name, row.qty * 2, row.unit ?? 'box');
for (const error of errors) console.log(error.message);
```

El tipo de `rows` sale del esquema: `{ name: string; qty: number; unit?: 'kg' | 'box' }[]`. Un campo con `required: true` siempre está; cualquier otro es opcional. `oneOf` reduce el tipo a sus opciones.

Cada campo del esquema acepta:

| Campo | Significado |
| --- | --- |
| `column` | El texto del encabezado que debe coincidir, sin espacios en los extremos. |
| `type` | `'string'`, `'number'`, `'integer'`, `'boolean'` o `'date'`. |
| `required` | Una celda vacía es un error. Sin él, una celda vacía deja la clave fuera de la fila. |
| `oneOf` | Los valores permitidos, comparados después de la conversión. |
| `parse` | `(value) => unknown`, se ejecuta primero, sobre el valor crudo de la celda. Devuelve `null` para tratar la celda como vacía. Si lanza, el mensaje del error pasa a ser el motivo. |
| `validate` | `(value) => string \| undefined`, se ejecuta al final sobre el valor convertido; un texto es el mensaje de error. O un [Standard Schema](https://standardschema.dev), cuya salida reemplaza el valor. |

El orden es `parse`, comprobación de vacío, conversión de tipo, `oneOf`, `validate`. La conversión acepta lo que una hoja suele contener:

| `type` | Acepta |
| --- | --- |
| `string` | Texto; los números y booleanos pasan a su texto. |
| `number` | Números, y texto como `" 3.5 "` o `"1e3"`. |
| `integer` | Lo mismo, cuando el número es entero. |
| `boolean` | Celdas `TRUE`/`FALSE`, `1` y `0`, y el texto `true`, `false`, `1`, `0` en mayúsculas o minúsculas. |
| `date` | Celdas de fecha, números de serie de Excel y texto ISO como `2024-05-06` o `2024-05-06T07:08:09`, leído en hora local. |

Las celdas de error como `#N/A` fallan con cualquier tipo.

Cada error es un `SchemaRowError`:

```ts title="row-error.d.ts" check=false
interface SchemaRowError {
  row: number;
  column: string;
  value: unknown;
  reason: 'required' | 'type' | 'oneOf' | 'invalid' | 'missingColumn';
  message: string;
}
```

- `row` es el número de fila desde 1, como lo muestra Excel, para que puedas señalar la celda.
- Una fila con algún error queda fuera de `rows`. Se informa cada celda que falla en esa fila, no solo la primera.
- Las filas vacías en todas las columnas del esquema se omiten, como en `sheetToObjects`.
- Una columna del esquema que no está en el encabezado da un error `missingColumn`, en la fila del encabezado, y ningún error por fila. Si esa columna es `required`, ninguna fila puede pasar, así que `rows` queda vacío. Si es opcional, las filas se leen sin ella.
- `headerRow` es la fila del encabezado contada desde cero y vale `0` por defecto.

### Standard Schema

Cualquier validador que implemente [Standard Schema](https://standardschema.dev) v1, como Zod, Valibot o ArkType, funciona sin adaptador. Úsalo por columna como `validate`, o para la fila entera como `options.rowSchema`. El esquema de fila se ejecuta sobre el objeto convertido de cada fila que pasó sus columnas, y su salida pasa a ser la fila, así que `rows` toma el tipo de salida del esquema de fila.

```ts title="row-schema.ts"
import fs from 'node:fs';
import { ExcelReader, readSheetWithSchema } from 'excel-bridge';
import type { StandardSchemaV1 } from 'excel-bridge';

const sheet = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx')).sheets[0];

const withTotal: StandardSchemaV1<unknown, { name: string; qty: number; double: number }> = {
  '~standard': {
    version: 1,
    vendor: 'example',
    validate: value => {
      const row = value as { name: string; qty: number };
      return row.qty > 1000
        ? { issues: [{ message: 'demasiados', path: ['qty'] }] }
        : { value: { ...row, double: row.qty * 2 } };
    },
  },
};

const { rows, errors } = readSheetWithSchema(
  sheet,
  {
    name: { column: 'Name', type: 'string', required: true },
    qty: { column: 'Qty', type: 'number', required: true },
  },
  { rowSchema: withTotal }
);
```

Un problema cuyo `path` empieza por una clave del esquema se informa en la columna de esa clave; cualquier otro recibe `column: ''` y el objeto de la fila entera como `value`. Todos tienen el motivo `invalid`.

> [!LIMIT]
> La función es síncrona. Un Standard Schema que valida de forma asíncrona, como un esquema de Zod con un refinamiento asíncrono, lanza un `ExcelBridgeError` con el código `UNSUPPORTED`.

## Tabla HTML a hoja

`tableToSheet(table, options?)` convierte una `<table>` en el `ExcelData` que recibe el escritor. Lee `rows`, `cells`, `rowSpan`, `colSpan`, `textContent` y `tagName`, así que cualquier objeto con esas propiedades sirve igual que un `HTMLTableElement` real.

```ts title="table-to-sheet.ts" run=false
import { ExcelWriter, downloadXlsx, tableToSheet } from 'excel-bridge';

const table = document.querySelector('table');
if (table) {
  const sheet = tableToSheet(table, { name: 'Report', headerStyle: true, skipHidden: true });
  downloadXlsx(new ExcelWriter().createWorkbookBuffer([sheet]), 'report');
}
```

| Opción | Por defecto | Efecto |
| --- | --- | --- |
| `name` | ninguno | El nombre de la hoja. |
| `raw` | `false` | Mantiene cada celda como texto. Si no, texto como `42`, `-7`, `3.5` o `1,234.5` pasa a número. El texto con ceros a la izquierda como `00123` sigue siendo texto. |
| `headerStyle` | ninguno | Un `CellStyle` para cada celda `<th>`, o `true` para negrita. |
| `skipHidden` | `false` | Omite las filas cuyo `display` calculado es `none`. Necesita `getComputedStyle`; sin él la opción no hace nada. |

- `rowspan` y `colspan` pasan a `mergeCells`, y las celdas siguientes se desplazan a la derecha del área combinada, como en el navegador. `rowspan="0"` llega hasta la última fila.
- Al texto se le colapsan los espacios y se le quitan los de los extremos. Una celda vacía es `null`.
- Un rango que cruza una fila oculta se acorta en esa fila.

## CSV

`sheetToCsv(sheet, options?)` escribe una hoja leída como CSV [RFC 4180](https://www.rfc-editor.org/rfc/rfc4180), y `csvToRows(text, options?)` lee CSV en filas que puedes pasar al escritor.

```ts title="csv.ts"
import fs from 'node:fs';
import { ExcelReader, createExcelFileBuffer, csvToRows, sheetToCsv } from 'excel-bridge';

const sheet = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx')).sheets[0];
const csv = sheetToCsv(sheet, { escapeFormulas: true, bom: true });

const rows = csvToRows('id,code,active\r\n1,00123,TRUE', { dynamicTyping: true });
const bytes = createExcelFileBuffer(rows);
```

`sheetToCsv` escribe:

| Celda | Texto CSV |
| --- | --- |
| Número | `String(value)`, como `1.5`. |
| Booleano | `TRUE` o `FALSE`. |
| Fecha | `YYYY-MM-DD`, o `YYYY-MM-DDTHH:MM:SS` cuando tiene hora, en hora local. |
| Error | Su texto, como `#N/A`. |
| Fórmula | Su resultado guardado. |
| Vacía o ausente | Un campo vacío. Cada registro tiene tantos campos como la fila más ancha. |

| Opción | Por defecto | Efecto |
| --- | --- | --- |
| `delimiter` | `','` | Un carácter que no sea una comilla ni un salto de línea. |
| `lineEnding` | `'\r\n'` | Entre registros. No hay uno después del último. |
| `bom` | `false` | Empieza con una marca de orden de bytes UTF-8, para que Excel abra bien el texto con acentos. |
| `escapeFormulas` | `false` | Pone `'` delante del texto que empieza por `=`, `+`, `-`, `@`, un tabulador o un retorno de carro. |

> [!WARNING]
> Las aplicaciones de hojas de cálculo ejecutan como fórmula un campo CSV que empieza por `=`. Activa `escapeFormulas` cuando la hoja contiene texto que escribieron personas fuera de tu control. Solo cambia las celdas de texto: el número `-1` sigue siendo `-1`, el texto `-1` pasa a `'-1`.

`csvToRows` lee campos entre comillas, comillas dobladas, saltos de línea dentro de comillas, CRLF, LF y una marca de orden de bytes inicial. Acepta el mismo `delimiter`. Sin opciones, cada campo es texto. Con `dynamicTyping: true`:

| Campo | Valor |
| --- | --- |
| `42`, `-2.5`, `1e3` | Un número. |
| `TRUE`, `false` | Un booleano, en mayúsculas o minúsculas. |
| Vacío | `null`. |
| `00123`, `+1`, `1.` | Texto, para que los códigos conserven sus ceros. |
| Un entero mayor que `Number.MAX_SAFE_INTEGER` | Texto, para que los identificadores largos conserven cada dígito. |

Una comilla que nunca se cierra lanza un `ExcelBridgeError` con el código `INVALID_FILE`. Cualquier otra comilla suelta se mantiene como texto.

## Escribe un archivo .xlsb

`createXlsbBuffer(sheets, options?)` escribe las mismas hojas `ExcelData[]` que acepta `ExcelWriter` en un libro binario de Excel (`.xlsb`), y `createXlsb(sheets, options?)` lo devuelve como un `Blob` con el tipo MIME de `.xlsb`. `options` es un `XlsbWriterOptions`: `{ creator?, title?, subject? }`. Ninguna de las dos funciones usa `ExcelWriter`, así que importar una no incluye el escritor de `.xlsx`.

```ts title="xlsb.ts"
import fs from 'node:fs';
import { createXlsbBuffer, parseXlsb } from 'excel-bridge';

const bytes = createXlsbBuffer([
  {
    data: [
      ['Item', 'Price', 'Sold on'],
      ['Tea', 2.5, new Date(2024, 0, 15)],
      ['Total', { formula: 'SUM(B2:B2)', result: 2.5 }, null],
    ],
    styles: {
      '0-0': { bold: true, background: '#DDEBF7', border: 'thin' },
      '1-1': { numberFormat: '#,##0.00' },
    },
    mergeCells: ['A5:C5'],
    options: { name: 'Sales', columnWidths: [20, 10, 14], freezePane: { row: 1 } },
  },
]);
fs.writeFileSync('sales.xlsb', bytes);
console.log(parseXlsb(bytes).sheets[0].data[2][1].value);
```

- **Se escribe:** números, texto (en la parte de cadenas compartidas), booleanos, valores de error, fechas (con el formato de fecha corta integrado de Excel, salvo que el estilo de la celda tenga un `numberFormat` de fecha), rangos combinados, ancho de columnas y `autoWidth`, alto de filas, filas y columnas ocultas, paneles inmovilizados y hojas ocultas y muy ocultas.
- **Estilos de celda:** negrita, cursiva, subrayado, tachado, color, fondo, nombre y tamaño de fuente, alineación horizontal y vertical, ajuste de texto, rotación, sangría, reducir hasta ajustar, formato de número, bordes (los cuatro lados y la diagonal, con los 13 estilos de línea y colores) y los indicadores de protección `locked` y `hidden`.
- **Las fórmulas se escriben como valores.** Una celda `{ formula, result }` guarda su `result` sin la fórmula, porque el escritor no codifica los tokens de las fórmulas, y una fórmula sin `result` se escribe como una celda vacía. Escribe un `.xlsx` con `ExcelWriter` para conservar las fórmulas.
- **El texto enriquecido** se escribe como texto plano, sin el formato de sus fragmentos.
- **No se escribe:** validación de datos, formatos condicionales, hipervínculos, imágenes, notas, tablas, autofiltros, vistas de hoja, configuración de página, protección ni niveles de esquema. Una hoja que usa alguno de ellos lanza un error `INVALID_INPUT` en vez de perderlo sin avisar.
- **Comprobaciones:** las mismas que hace `ExcelWriter` con lo que recibe (nombres de hoja, valores, fechas, colores, estilos de borde, alto de filas, ancho de columnas, combinaciones y paneles inmovilizados), más los límites del formato: el nombre de una fuente tiene como mucho 31 caracteres, un formato de número como mucho 255 y un libro como mucho 65.430 estilos de celda distintos.

El ancho de las columnas se guarda en 1/256 de carácter, así que un ancho se vuelve a leer redondeado a ese paso.

## Lee y escribe OpenDocument (.ods)

`parseOds(bytes, options?)` lee una hoja de cálculo OpenDocument, el formato que LibreOffice Calc guarda por defecto, y devuelve el mismo `ParsedWorkbook` que `parseExcel`. `createOdsBuffer(sheets, options?)` escribe como `.ods` las mismas hojas `ExcelData` que acepta `ExcelWriter`, y `createOds(sheets, options?)` las devuelve como `Blob`. Son exportaciones aparte: importarlas no incluye el lector ni el escritor de `.xlsx`, e importar `ExcelReader` o `ExcelWriter` no las incluye a ellas.

```ts title="ods.ts"
import fs from 'node:fs';
import { createOdsBuffer, note, parseOds, readNotes } from 'excel-bridge';

const bytes = createOdsBuffer(
  [
    {
      data: [
        ['Artículo', 'Cant.', 'Precio', 'Total'],
        ['Manzana', 3, 1.5, { formula: 'B2*C2', result: 4.5 }],
        ['Pera', 2, 0.25, { formula: 'B3*C3', result: 0.5 }],
      ],
      styles: { '0-0': { bold: true, background: '#DDEEFF' }, '1-2': { numberFormat: '"$"#,##0.00' } },
      mergeCells: ['A5:D5'],
      notes: [note('A1', 'Revisado el lunes', { author: 'Ana' })],
      options: { name: 'Ventas', columnWidths: [20], freezePane: { row: 1 } },
    },
  ],
  { title: 'Ventas' }
);
fs.writeFileSync('ventas.ods', bytes);

const workbook = parseOds(fs.readFileSync('ventas.ods'), { notes: readNotes() });
const total = workbook.sheets[0].data[1][3];
console.log(total.formula, total.value, workbook.sheets[0].notes);
```

En el navegador, `await parseOdsFromFile(file)` lee un `File` o cualquier otro `Blob`. `parseOds` acepta las mismas opciones que `ExcelReader`: los límites, y `notes: readNotes()` para leer los comentarios como notas. `createOdsBuffer` acepta `{ creator?, title?, subject? }`. `detectSpreadsheetFormat` devuelve `'ods'` para un archivo cuya primera entrada ZIP es el `mimetype` de una hoja de cálculo OpenDocument, así que un mismo manejador de subidas puede pasar cada archivo a su lector.

El lector lee:

- **Valores:** números, porcentajes y monedas como números, fechas como `Date` en hora local, booleanos, texto y resultados de error como `#DIV/0!` o el `Err:502` de LibreOffice. Una hora como `10:30` se lee como un `Date` del 30 de diciembre de 1899, igual que una hora de Excel, y una duración de más de 24 horas pasa a los días siguientes.
- **Fórmulas:** `formula` en sintaxis A1, convertida desde OpenFormula (`[.A1]` pasa a `A1`, `[$Hoja2.A1:.B2]` a `Hoja2!A1:B2`, `;` a `,`, y se quita el prefijo `COM.MICROSOFT.`), con el resultado guardado como `value`. Una fórmula sin resultado guardado se lee como una celda `empty` con su `formula`.
- **Estilos:** negrita, cursiva, subrayado, tachado, color, fuente, tamaño, fondo, bordes, alineación, ajuste de texto, giro, reducir hasta ajustar y `numberFormat`, del estilo propio de la celda y de los estilos con nombre que hereda. Los formatos de número se leen para números, porcentajes, monedas, fechas, horas, notación científica, fracciones y texto, con hasta tres secciones.
- **Diseño:** rangos combinados, hojas ocultas, paneles inmovilizados, ancho de las columnas, alto de las filas, filas y columnas ocultas y grupos de esquema. LibreOffice enumera todas las filas y columnas de la hoja, así que el diseño solo se lee hasta el último valor o rango combinado.
- **Propiedades del documento** en `metadata` y, con `notes: readNotes()`, los comentarios como notas con su texto, su autor y su visibilidad.

Las filas y celdas repetidas se expanden en celdas separadas y cuentan para `maxCells`. Las filas y columnas vacías que rellenan el resto de una hoja de LibreOffice se saltan sin reservar memoria, y un archivo que repite un valor mil millones de veces lanza `LIMIT_EXCEEDED` antes de reservar nada.

El escritor escribe valores, fechas, booleanos, texto, fórmulas (convertidas a OpenFormula, con su `result` opcional), valores de error, rangos combinados, ancho de columnas y `autoWidth`, alto de filas, filas y columnas ocultas, hojas ocultas, paneles inmovilizados, notas y los estilos de celda de la lista anterior. Una fecha sin un `numberFormat` de fecha recibe `yyyy-mm-dd`. Un `Date` del 30 o el 31 de diciembre de 1899, que es como se lee una hora del día de una hoja de cálculo, se escribe como hora con `[h]:mm:ss`, salvo que tenga un `numberFormat` de fecha u hora. La entrada `mimetype` va primero y sin comprimir, como exige el formato OpenDocument.

> [!LIMIT]
> El escritor omite, sin error, lo que no convierte: validaciones, formatos condicionales, hipervínculos, imágenes, tablas, autofiltros, niveles de esquema, la vista de la hoja, la configuración de página, la protección, el formato de los fragmentos de texto enriquecido (se escribe su texto) y los estilos `indent`, `locked` y `hidden`. Consulta [Límites y alternativas](../../limitations/#hojas-de-calculo-opendocument) para los detalles que cambian entre los formatos.


## Escribe un archivo .xls antiguo

`createXlsBuffer(sheets, options?)` escribe un libro de Excel 97-2003 (`.xls`, el formato BIFF8) a partir de las mismas hojas `ExcelData` que recibe `ExcelWriter`, para los sistemas que solo aceptan `.xls`. `createXls(sheets, options?)` lo devuelve como un `Blob` de tipo `XLS_CONTENT_TYPE` (`application/vnd.ms-excel`). El escritor es su propia exportación, así que `ExcelWriter` no crece cuando lo importas.

```ts title="write-xls.ts"
import fs from 'node:fs';
import { createXlsBuffer, definedNames } from 'excel-bridge';

const bytes = createXlsBuffer(
  [
    {
      data: [
        ['Product', 'Qty', 'Price', 'Total'],
        ['Apple', 3, 1.25, { formula: 'B2*C2', result: 3.75 }],
        ['Pear', 2, 0.5, { formula: 'B3*C3', result: 1 }],
        ['Total', null, null, { formula: 'SUM(D2:D3)*(1+Tax)', result: 4.94 }],
        ['Ordered', new Date(2024, 1, 29)],
      ],
      styles: {
        '0-0': { bold: true, color: '#FFFFFF', background: '#1F4E78' },
        '1-2': { numberFormat: '#,##0.00' },
      },
      mergeCells: ['A6:D6'],
      options: { name: 'Sales', freezePane: { row: 1 }, columnWidths: [16, 8, 8, 10] },
    },
  ],
  { definedNames: definedNames([{ name: 'Tax', refersTo: '0.04' }]) }
);
fs.writeFileSync('sales.xls', bytes);
```

- **Valores:** números, texto, booleanos, errores, texto enriquecido con sus fragmentos, y fechas, que se escriben como números con el formato de fecha corta integrado, a menos que el estilo de la celda tenga un `numberFormat` de fecha.
- **Estilos:** negrita, cursiva, subrayado, tachado, color, tamaño y nombre de la fuente, color de relleno, bordes con sus 13 estilos de línea y sus colores, bordes diagonales, alineación horizontal y vertical, ajuste de texto, rotación, sangría (hasta 15), reducir hasta ajustar, formatos de número y las marcas `locked` y `hidden`. Un `.xls` tiene una paleta de 56 colores: los primeros 56 colores distintos del libro se guardan exactos, y cualquier color posterior toma el más cercano de ellos.
- **Diseño:** rangos combinados, ancho de columnas y `autoWidth`, alto de filas, filas y columnas ocultas, niveles de esquema, paneles inmovilizados y hojas ocultas y muy ocultas. `options.definedNames` acepta la misma parte de [`definedNames()`](../layout/#nombres-definidos) que `ExcelWriter`.
- **Las fórmulas** se escriben como los tokens de Excel, con su `result` como valor en caché: operadores, números, texto, booleanos, errores, constantes de matriz, referencias, columnas y filas completas, referencias a otras hojas del libro, nombres definidos y las funciones integradas de Excel 97-2003. Excel recalcula todas las fórmulas al abrir el archivo. Una fórmula sin `result` se guarda con un valor en caché vacío, así que un lector que no calcula la muestra vacía.
- **Las fórmulas que no puede escribir** conservan solo su `result`, y la celda queda vacía si no lo tienen: funciones posteriores a Excel 2003 (`IFERROR`, `SUMIFS`, `XLOOKUP` y otros nombres `_xlfn.`), referencias a otros libros, referencias estructuradas a tablas, constantes de texto de más de 255 caracteres y referencias más allá de la fila 65.536 o la columna IV.
- **No se escribe:** validación de datos, formatos condicionales, hipervínculos, imágenes, notas, tablas, autofiltros, configuración de página, vistas de hoja, protección ni propiedades del documento. El archivo usa el sistema de fechas de 1900.

Una hoja admite como máximo 65.536 filas y 256 columnas, un libro como máximo 4.050 estilos de celda distintos y 510 fuentes distintas, y una celda como máximo 32.767 caracteres. Una celda, un rango combinado, una fila o columna oculta o un panel inmovilizado fuera de la cuadrícula lanza un `ExcelBridgeError` con código `INVALID_INPUT`, igual que las comprobaciones de entrada de `ExcelWriter`.
