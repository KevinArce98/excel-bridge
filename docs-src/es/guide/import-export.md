---
title: Importa y exporta
description: Valida una hoja importada contra un esquema con tipos y una lista de errores fila por fila, convierte una tabla HTML en una hoja, y lee y escribe CSV.
group: Guía
groupOrder: 2
order: 6.5
---

# Importa y exporta

Tres ayudas para los datos que entran y salen alrededor de un libro. Cada una es su propia exportación, así que importar solo `ExcelWriter` o `ExcelReader` no las incluye.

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
