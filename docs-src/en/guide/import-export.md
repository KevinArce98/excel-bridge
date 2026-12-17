---
title: Import and export
description: Validate an imported sheet against a typed schema with a row-by-row error list, turn an HTML table into a sheet, and read and write CSV.
group: Guide
groupOrder: 2
order: 6.5
---

# Import and export

Three helpers for the data that comes in and goes out around a workbook. Each is its own export, so importing `ExcelWriter` or `ExcelReader` alone does not ship them.

## Validate an import

`readSheetWithSchema(sheet, schema, options?)` reads a sheet like [`sheetToObjects`](../objects/), then checks and converts every cell against a schema. It returns `{ rows, errors }`: the rows that passed, and one error for each cell that did not.

```ts title="read-with-schema.ts"
import fs from 'node:fs';
import { ExcelReader, readSheetWithSchema } from 'excel-bridge';

const sheet = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx')).sheets[0];

const { rows, errors } = readSheetWithSchema(sheet, {
  name: { column: 'Name', type: 'string', required: true },
  qty: { column: 'Qty', type: 'integer', required: true, validate: qty => (qty > 0 ? undefined : 'must be above 0') },
  unit: { column: 'Unit', type: 'string', oneOf: ['kg', 'box'] },
});

for (const row of rows) console.log(row.name, row.qty * 2, row.unit ?? 'box');
for (const error of errors) console.log(error.message);
```

The type of `rows` comes from the schema: `{ name: string; qty: number; unit?: 'kg' | 'box' }[]`. A field with `required: true` is always there; any other field is optional. `oneOf` narrows the type to its options.

Each schema field takes:

| Field | Meaning |
| --- | --- |
| `column` | The header text to match, after trimming. |
| `type` | `'string'`, `'number'`, `'integer'`, `'boolean'` or `'date'`. |
| `required` | An empty cell is an error. Without it, an empty cell leaves the key out of the row. |
| `oneOf` | The allowed values, compared after conversion. |
| `parse` | `(value) => unknown`, runs first, on the raw cell value. Return `null` to treat the cell as empty. If it throws, the error message becomes the reason. |
| `validate` | `(value) => string \| undefined`, runs last on the converted value; a string is the error message. Or a [Standard Schema](https://standardschema.dev), whose output replaces the value. |

The order is `parse`, empty check, type conversion, `oneOf`, `validate`. Conversion accepts what a spreadsheet usually holds:

| `type` | Accepts |
| --- | --- |
| `string` | Text; numbers and booleans become their text. |
| `number` | Numbers, and text such as `" 3.5 "` or `"1e3"`. |
| `integer` | The same, when the number is whole. |
| `boolean` | `TRUE`/`FALSE` cells, `1` and `0`, and the text `true`, `false`, `1`, `0` in any case. |
| `date` | Date cells, Excel serial numbers, and ISO text such as `2024-05-06` or `2024-05-06T07:08:09`, read as local time. |

Error cells such as `#N/A` fail every type.

Each error is a `SchemaRowError`:

```ts title="row-error.d.ts" check=false
interface SchemaRowError {
  row: number;
  column: string;
  value: unknown;
  reason: 'required' | 'type' | 'oneOf' | 'invalid' | 'missingColumn';
  message: string;
}
```

- `row` is the 1-based row number as Excel shows it, so you can point people at the cell.
- A row with any error is left out of `rows`. Every failing cell of that row is reported, not only the first.
- Rows that are empty in every schema column are skipped, as in `sheetToObjects`.
- A schema column that is not in the header gives one `missingColumn` error, on the header row, and no per-row errors. If that column is `required`, no row can pass, so `rows` is empty. If it is optional, the rows are read without it.
- `headerRow` is the zero-based header row and defaults to `0`.

### Standard Schema

Any validator that implements [Standard Schema](https://standardschema.dev) v1, such as Zod, Valibot or ArkType, works without an adapter. Use one per column as `validate`, or for the whole row as `options.rowSchema`. The row schema runs on the converted object of each row that passed its columns, and its output becomes the row, so `rows` takes the row schema's output type.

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
        ? { issues: [{ message: 'too many', path: ['qty'] }] }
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

An issue whose `path` starts with a schema key is reported on that key's column; any other issue gets `column: ''` and the whole row object as `value`. All of them have the reason `invalid`.

> [!LIMIT]
> The function is synchronous. A Standard Schema that validates asynchronously, such as a Zod schema with an async refinement, throws an `ExcelBridgeError` with the code `UNSUPPORTED`.

## HTML table to sheet

`tableToSheet(table, options?)` turns a `<table>` into the `ExcelData` the writer takes. It reads `rows`, `cells`, `rowSpan`, `colSpan`, `textContent` and `tagName`, so any object with those works as well as a real `HTMLTableElement`.

```ts title="table-to-sheet.ts" run=false
import { ExcelWriter, downloadXlsx, tableToSheet } from 'excel-bridge';

const table = document.querySelector('table');
if (table) {
  const sheet = tableToSheet(table, { name: 'Report', headerStyle: true, skipHidden: true });
  downloadXlsx(new ExcelWriter().createWorkbookBuffer([sheet]), 'report');
}
```

| Option | Default | Effect |
| --- | --- | --- |
| `name` | none | The sheet name. |
| `raw` | `false` | Keep every cell as text. Otherwise text such as `42`, `-7`, `3.5` or `1,234.5` becomes a number. Text with leading zeros such as `00123` stays text. |
| `headerStyle` | none | A `CellStyle` for every `<th>` cell, or `true` for bold. |
| `skipHidden` | `false` | Leave out rows whose computed `display` is `none`. Needs `getComputedStyle`; without it the option does nothing. |

- `rowspan` and `colspan` become `mergeCells`, and later cells move right past the merged area, as in the browser. `rowspan="0"` spans to the last row.
- The text has its whitespace collapsed and trimmed. An empty cell is `null`.
- A span over a hidden row shrinks by that row.

## CSV

`sheetToCsv(sheet, options?)` writes a parsed sheet as [RFC 4180](https://www.rfc-editor.org/rfc/rfc4180) CSV, and `csvToRows(text, options?)` reads CSV into rows you can hand to the writer.

```ts title="csv.ts"
import fs from 'node:fs';
import { ExcelReader, createExcelFileBuffer, csvToRows, sheetToCsv } from 'excel-bridge';

const sheet = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx')).sheets[0];
const csv = sheetToCsv(sheet, { escapeFormulas: true, bom: true });

const rows = csvToRows('id,code,active\r\n1,00123,TRUE', { dynamicTyping: true });
const bytes = createExcelFileBuffer(rows);
```

`sheetToCsv` writes:

| Cell | CSV text |
| --- | --- |
| Number | `String(value)`, such as `1.5`. |
| Boolean | `TRUE` or `FALSE`. |
| Date | `YYYY-MM-DD`, or `YYYY-MM-DDTHH:MM:SS` when it has a time, in local time. |
| Error | Its text, such as `#N/A`. |
| Formula | Its cached result. |
| Empty or missing | An empty field. Every record has as many fields as the widest row. |

| Option | Default | Effect |
| --- | --- | --- |
| `delimiter` | `','` | One character other than a quote or a line break. |
| `lineEnding` | `'\r\n'` | Between records. There is none after the last one. |
| `bom` | `false` | Start with a UTF-8 byte order mark, so Excel opens accented text correctly. |
| `escapeFormulas` | `false` | Put `'` before text that starts with `=`, `+`, `-`, `@`, a tab or a carriage return. |

> [!WARNING]
> Spreadsheet apps run a CSV field that starts with `=` as a formula. Set `escapeFormulas` when the sheet holds text that people outside your control typed. It changes text cells only: the number `-1` stays `-1`, the text `-1` becomes `'-1`.

`csvToRows` reads quoted fields, doubled quotes, line breaks inside quotes, CRLF, LF and a leading byte order mark. It takes the same `delimiter`. Without options every field is text. With `dynamicTyping: true`:

| Field | Value |
| --- | --- |
| `42`, `-2.5`, `1e3` | A number. |
| `TRUE`, `false` | A boolean, in any case. |
| Empty | `null`. |
| `00123`, `+1`, `1.` | Text, so codes keep their zeros. |
| An integer beyond `Number.MAX_SAFE_INTEGER` | Text, so long IDs keep every digit. |

A quote that never closes throws an `ExcelBridgeError` with the code `INVALID_FILE`. Any other stray quote is kept as text.
