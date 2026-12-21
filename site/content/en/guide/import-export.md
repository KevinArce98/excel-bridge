---
title: Import and export
description: Validate an imported sheet against a typed schema with a row-by-row error list, turn an HTML table into a sheet, read and write CSV, read and write OpenDocument spreadsheets (.ods), and write .xlsb and legacy Excel 97-2003 .xls files.
group: Guide
groupOrder: 2
order: 6.5
---

# Import and export

Helpers for the data that comes in and goes out around a workbook. Each is its own export, so importing `ExcelWriter` or `ExcelReader` alone does not ship them.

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

## Write an .xlsb file

`createXlsbBuffer(sheets, options?)` writes the same `ExcelData[]` sheets that `ExcelWriter` takes to an Excel Binary Workbook (`.xlsb`), and `createXlsb(sheets, options?)` returns it as a `Blob` with the `.xlsb` MIME type. `options` is an `XlsbWriterOptions`: `{ creator?, title?, subject? }`. Neither function uses `ExcelWriter`, so importing one does not ship the `.xlsx` writer.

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

- **Written:** numbers, text (in the shared strings part), booleans, error values, dates (with Excel's built-in short date format unless the cell's style has a date `numberFormat`), merged ranges, column widths and `autoWidth`, row heights, hidden rows and columns, freeze panes, and hidden and very hidden sheets.
- **Cell styles:** bold, italic, underline, strike, colour, background, font name and size, horizontal and vertical alignment, wrap, rotation, indent, shrink to fit, number format, borders (the four sides and the diagonal, with the 13 line styles and colours) and the `locked` and `hidden` protection flags.
- **Formulas are written as values.** A `{ formula, result }` cell stores its `result` without the formula, because the writer does not encode formula tokens, and a formula without `result` is written as an empty cell. Write an `.xlsx` with `ExcelWriter` to keep formulas.
- **Rich text** is written as its plain text, without the runs' formatting.
- **Not written:** data validation, conditional formats, hyperlinks, images, notes, tables, autofilters, sheet views, page setup, protection and outline levels. A sheet that uses one of them throws an `INVALID_INPUT` error instead of losing it without a word.
- **Checks:** the same input checks as `ExcelWriter` (sheet names, values, dates, colours, border styles, row heights, column widths, merges and freeze panes), plus the limits of the format: a font name has at most 31 characters, a number format at most 255, and a workbook at most 65,430 distinct cell styles.

Column widths are stored in 1/256 of a character, so a width reads back rounded to that step.

## Read and write OpenDocument (.ods)

`parseOds(bytes, options?)` reads an OpenDocument spreadsheet, the format LibreOffice Calc saves by default, into the same `ParsedWorkbook` that `parseExcel` returns. `createOdsBuffer(sheets, options?)` writes the same `ExcelData` sheets that `ExcelWriter` takes as an `.ods`, and `createOds(sheets, options?)` returns it as a `Blob`. They are separate exports: importing them does not ship the `.xlsx` reader or writer, and importing `ExcelReader` or `ExcelWriter` does not ship them.

```ts title="ods.ts"
import fs from 'node:fs';
import { createOdsBuffer, note, parseOds, readNotes } from 'excel-bridge';

const bytes = createOdsBuffer(
  [
    {
      data: [
        ['Item', 'Qty', 'Price', 'Total'],
        ['Apple', 3, 1.5, { formula: 'B2*C2', result: 4.5 }],
        ['Pear', 2, 0.25, { formula: 'B3*C3', result: 0.5 }],
      ],
      styles: { '0-0': { bold: true, background: '#DDEEFF' }, '1-2': { numberFormat: '"$"#,##0.00' } },
      mergeCells: ['A5:D5'],
      notes: [note('A1', 'Checked on Monday', { author: 'Ann' })],
      options: { name: 'Sales', columnWidths: [20], freezePane: { row: 1 } },
    },
  ],
  { title: 'Sales' }
);
fs.writeFileSync('sales.ods', bytes);

const workbook = parseOds(fs.readFileSync('sales.ods'), { notes: readNotes() });
const total = workbook.sheets[0].data[1][3];
console.log(total.formula, total.value, workbook.sheets[0].notes);
```

In the browser, `await parseOdsFromFile(file)` reads a `File` or any other `Blob`. `parseOds` takes the same options as `ExcelReader`: the limits, and `notes: readNotes()` to read comments as notes. `createOdsBuffer` takes `{ creator?, title?, subject? }`. `detectSpreadsheetFormat` returns `'ods'` for a file whose first ZIP entry is the OpenDocument spreadsheet `mimetype`, so one upload handler can send each file to its reader.

The reader reads:

- **Values:** numbers, percentages and currencies as numbers, dates as `Date`s in local time, booleans, text and error results such as `#DIV/0!` or LibreOffice's `Err:502`. A time such as `10:30` reads as a `Date` on 30 December 1899, as an Excel time does, and a duration over 24 hours moves to the next days.
- **Formulas:** `formula` in A1 syntax, converted from OpenFormula (`[.A1]` becomes `A1`, `[$Sheet2.A1:.B2]` becomes `Sheet2!A1:B2`, `;` becomes `,`, and the `COM.MICROSOFT.` prefix is removed), with the cached result as `value`. A formula without a cached result reads as an `empty` cell with its `formula`.
- **Styles:** bold, italic, underline, strikethrough, colour, font, size, background, borders, alignment, wrap, rotation, shrink to fit and `numberFormat`, from the cell's own style and the named styles it inherits. Number formats are read for numbers, percentages, currencies, dates, times, scientific notation, fractions and text, with up to three sections.
- **Layout:** merged ranges, hidden sheets, freeze panes, column widths, row heights, hidden rows and columns and outline groups. LibreOffice lists every row and column of the sheet, so the layout is read only up to the last value or merged range.
- **Document properties** in `metadata`, and with `notes: readNotes()`, comments as notes with their text, author and visibility.

Repeated rows and cells are expanded into separate cells and count against `maxCells`. The empty rows and columns that fill the rest of a LibreOffice sheet are skipped without allocating them, and a file that repeats a value a billion times throws `LIMIT_EXCEEDED` before allocating anything.

The writer writes values, dates, booleans, text, formulas (converted to OpenFormula, with their optional `result`), error values, merged ranges, column widths and `autoWidth`, row heights, hidden rows and columns, hidden sheets, freeze panes, notes and the cell styles listed above. A date without a date `numberFormat` gets `yyyy-mm-dd`. A `Date` on 30 or 31 December 1899, which is how a time of day reads from a spreadsheet, is written as a time with `[h]:mm:ss` unless it has a date or time `numberFormat`. The `mimetype` entry comes first and is stored uncompressed, as the OpenDocument format requires.

> [!LIMIT]
> The writer leaves out, without an error, what it does not convert: validations, conditional formats, hyperlinks, images, tables, autofilters, outline levels, the sheet view, page setup, protection, the formatting of rich text runs (their text is written) and the `indent`, `locked` and `hidden` styles. See [Limits and alternatives](../../limitations/#opendocument-spreadsheets) for the details that change between the formats.


## Write a legacy .xls file

`createXlsBuffer(sheets, options?)` writes an Excel 97-2003 workbook (`.xls`, the BIFF8 format) from the same `ExcelData` sheets that `ExcelWriter` takes, for systems that only accept `.xls`. `createXls(sheets, options?)` returns it as a `Blob` of type `XLS_CONTENT_TYPE` (`application/vnd.ms-excel`). The writer is its own export, so `ExcelWriter` does not grow when you import it.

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

- **Values:** numbers, text, booleans, errors, rich text with its runs, and dates, which are written as numbers with the built-in short date format unless the cell's style has a date `numberFormat`.
- **Styles:** bold, italic, underline, strikethrough, font colour, size and name, fill colour, borders with their 13 line styles and colours, diagonal borders, horizontal and vertical alignment, wrapping, rotation, indent (up to 15), shrink to fit, number formats and the `locked` and `hidden` flags. An `.xls` has a palette of 56 colours: the first 56 different colours of the workbook are stored exactly, and any later one takes the nearest of them.
- **Layout:** merged ranges, column widths and `autoWidth`, row heights, hidden rows and columns, outline levels, freeze panes, and hidden and very hidden sheets. `options.definedNames` takes the same [`definedNames()`](../layout/#defined-names) part as `ExcelWriter`.
- **Formulas** are written as Excel's tokens with their `result` as the cached value: operators, numbers, text, booleans, errors, array constants, references, whole columns and rows, references to other sheets of the workbook, defined names and the built-in functions of Excel 97-2003. Excel recalculates every formula when it opens the file. A formula without a `result` is stored with an empty cached value, so a reader that does not calculate shows it empty.
- **Formulas it cannot write** keep only their `result`, and the cell is empty without one: functions newer than Excel 2003 (`IFERROR`, `SUMIFS`, `XLOOKUP` and other `_xlfn.` names), references to other workbooks, structured table references, text constants longer than 255 characters and references beyond row 65,536 or column IV.
- **Not written:** data validation, conditional formats, hyperlinks, images, notes, tables, autofilters, page setup, sheet views, protection and document properties. The file uses the 1900 date system.

A sheet holds at most 65,536 rows and 256 columns, a workbook at most 4,050 different cell styles and 510 different fonts, and a cell at most 32,767 characters. A cell, merge, hidden row or column, or freeze pane outside the grid throws an `ExcelBridgeError` with code `INVALID_INPUT`, as do the input checks of `ExcelWriter`.
