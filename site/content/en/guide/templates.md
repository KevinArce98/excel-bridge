---
title: Fill a template
description: Fill placeholders, repeat a template row or patch cells in an existing .xlsx and keep its images, charts, pivots, print setup and styles.
group: Guide
groupOrder: 2
order: 7.5
---

# Fill a template

`fillTemplate` and `patchWorkbook` change cell values in an existing `.xlsx`, and can repeat a styled template row once per item, and copy every other part of the file through unchanged. A template made in Excel keeps its logos, charts, pivot tables, comments, Excel tables, defined names, print setup, themes, macros and styles.

`Workbook` rebuilds a file from what the library models, so it drops those parts. Use these two functions when the file came from a designer and must stay as it is.

```ts title="invoice.ts" run=false
import fs from 'node:fs';
import { fillTemplate } from 'excel-bridge';

const template = fs.readFileSync('invoice-template.xlsx');
const invoice = fillTemplate(template, {
  customer: 'Acme Ltd',
  issued: new Date(2026, 11, 4),
  total: { formula: 'SUM(D8:D20)' },
  lines: [
    ['Laptop', 2, 999.99],
    ['Dock', 2, 149.5],
  ],
});
fs.writeFileSync('invoice.xlsx', invoice);
```

Both functions take a `Uint8Array` or an `ArrayBuffer` and return the new file as a `Uint8Array`. Pass `{ maxPartBytes, maxTotalBytes }` as the last argument to change the [reader limits](../errors/).

## Placeholders

Write `{{name}}` in a cell of the template. Spaces inside the braces are ignored, so `{{ name }}` works too. Placeholders are found in shared strings, inline strings and plain text cells, on every sheet.

| The cell holds | The value | The cell becomes |
| --- | --- | --- |
| Only `{{total}}` | A number, boolean, `{ formula }`, `{ error }` or `{ text }` | That typed value, with the cell's style kept |
| Only `{{issued}}` | A `Date` | A date serial, with the cell's style kept. The style must have a date number format, or the call throws `INVALID_INPUT` |
| Only `{{note}}` | `null` or `undefined` | An empty cell with the same style |
| Only `{{lines}}` | A 2D array | A block of cells, described below |
| `Dear {{customer}},` | Text, a number, a boolean or `null` | Text with the placeholder replaced. Booleans become `TRUE` or `FALSE` and `null` becomes empty. Other values throw `INVALID_INPUT` |

A placeholder whose name is not in the data stays as it is. New text is written as an inline string, so `xl/sharedStrings.xml` is not rewritten. A rich-text cell with a placeholder becomes plain text.

## Blocks of rows

A 2D array whose placeholder is alone in a cell fills a block that starts at that cell. Rows go downward and columns rightward.

- Each column takes the style of the cell in the placeholder's row and the same column, or the placeholder's style if that cell does not exist. Style the first row of the block in the template, including a date format for date columns.
- By default the block overwrites the cells under it, so leave enough empty rows below it. Pass `{ insertRows: true }` to insert rows instead, as the next section describes.
- Two placeholders that would fill the same cell throw `INVALID_INPUT`.
- An empty array clears the placeholder cell.

## Repeat a template row

Pass `{ insertRows: true }` and a block grows the sheet instead of overwriting it. The placeholder's row becomes a template row: a block of N rows fills it and N - 1 copies inserted right below it, and the rest of the sheet moves down.

```ts title="grow.ts"
import { ExcelWriter, fillTemplate, parseExcel } from 'excel-bridge';

const template = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Item', 'Qty', 'Price', 'Total'],
      ['{{lines}}', null, null, { formula: 'B2*C2' }],
      ['Total', null, null, { formula: 'SUM(D2:D2)' }],
    ],
    styles: { '1-2': { numberFormat: '#,##0.00', background: '#FFF2CC' } },
    options: { name: 'Invoice' },
  },
]);

const invoice = fillTemplate(
  template,
  {
    lines: [
      ['Laptop', 2, 999.99],
      ['Dock', 2, 149.5],
      ['Cable', 5, 9.9],
    ],
  },
  { insertRows: true }
);
const rows = parseExcel(invoice).sheets[0].data;
console.log(rows[3][3].formula, rows[4][3].formula);
```

The example prints `B4*C4 SUM(D2:D4)`: the copy of `B2*C2` reads its own row, and the total below the lines now covers all three.

Each inserted row is a copy of the template row:

- Its cells keep their styles, and its row height and other row settings are copied.
- Text and numbers that no placeholder replaces are copied as they are.
- A formula moves to its row, like a fill down: `B2*C2` becomes `B3*C3`. The copy has no stored value until Excel recalculates.
- A merged range inside the template row is copied to each new row.
- Other placeholders in the template row are filled on every copy. Two blocks in the same row grow it together, to the length of the longer one; the shorter block leaves its placeholder cell empty on the extra rows.

The rows below move down, and everything that points at them follows: formulas on every sheet, merged cells, conditional formats, data validations, hyperlinks, the autofilter, page breaks, defined names and the print area, notes, Excel tables, pivot cache sources, chart series, and images and charts anchored below the template row.

A range that covers the template row grows to cover its copies. `SUM(D2:D2)` becomes `SUM(D2:D4)`, and so does an Excel table, a chart series, a validation or a conditional format on the template row and the print area. This differs from Excel's own Insert, which leaves alone a range that ends right above the inserted rows. A single-cell reference to the template row stays on it, and formulas inside the template row do not grow, so a running total such as `SUM($D$2:D2)` stays a running total.

A shared formula stays shared when every cell still reads the same cells after the move. Otherwise each cell gets its own formula.

> [!LIMIT]
> A block of one row inserts nothing, and an empty block only clears its placeholder cell: the template row stays. Hyperlinks in the template row are not copied. An array formula over several cells or a data table in the template row throws `UNSUPPORTED`, and rows pushed past row 1,048,576 throw `INVALID_INPUT`. References to other workbooks and 3D references such as `Jan:Dec!A1` are not changed. The cached values of charts and pivot tables are kept as they are, and the values you pass, such as a `{ formula }`, are written exactly as given.

## Patch cells directly

`patchWorkbook` sets cells by sheet name and A1 reference. It needs no placeholders.

```ts title="patch.ts"
import fs from 'node:fs';
import { parseExcel, patchWorkbook } from 'excel-bridge';

const patched = patchWorkbook(fs.readFileSync('sales.xlsx'), [
  { sheet: 'Sales', cell: 'B2', value: 42 },
  { sheet: 'Sales', cell: 'C2', value: { formula: 'B2*2' } },
  { sheet: 'Sales', cell: 'A5', value: 'Checked' },
]);
fs.writeFileSync('sales-checked.xlsx', patched);
console.log(parseExcel(patched).sheets[0].data[1][1].value);
```

An existing cell keeps its style. A cell that does not exist is created in its row, in column order, and the row is created in row order if needed. A new cell has no style, so a `Date` can only go into an existing cell formatted as a date. When two edits name the same cell, the last one wins. A sheet name that does not exist throws `INVALID_INPUT`.

An edit `{ sheet, duplicateRow, count? }` copies a row below itself, `count` times (one by default), with the same rules as a [growing block](#repeat-a-template-row). `duplicateRow` is the row number Excel shows, from 1. Edits apply in order, so a cell edit after it addresses the sheet as it is after the copy.

```ts title="duplicate.ts"
import fs from 'node:fs';
import { parseExcel, patchWorkbook } from 'excel-bridge';

const patched = patchWorkbook(fs.readFileSync('sales.xlsx'), [
  { sheet: 'Sales', duplicateRow: 2, count: 2 },
  { sheet: 'Sales', cell: 'A3', value: 'b' },
  { sheet: 'Sales', cell: 'A4', value: 'c' },
]);
console.log(parseExcel(patched).sheets[0].data.map(row => row[0].value));
```

## What changes in the file

- Only the worksheets with edits are rewritten, and only the edited `<c>` and `<row>` elements change. Everything else in those sheets, including elements this library does not know, stays byte for byte.
- When rows are inserted, the rows below them and the ranges and parts listed in [Repeat a template row](#repeat-a-template-row) are rewritten too. A sheet that never names the edited sheet is left as it is.
- `xl/workbook.xml` gets `fullCalcOnLoad="1"` on `<calcPr>`, so Excel recalculates every formula when it opens the file.
- `xl/calcChain.xml` is removed, with its entry in `[Content_Types].xml` and its relationship in `xl/_rels/workbook.xml.rels`. Excel rebuilds it.
- Every other part is copied through with the same content. The zip itself is written again, so the compressed bytes and timestamps differ.
- A formula you set has no stored value unless you give it a `result`. Other formulas keep the value the file stored until Excel recalculates.
- When no placeholder matches, nothing is edited and every part keeps its content.

> [!LIMIT]
> A cell that holds a shared formula other cells use, or that sits inside an array formula or a data table, throws `UNSUPPORTED`, because editing it would break those formulas. A cell that only follows a shared formula can be edited and becomes a plain value.

> [!NOTE]
> The output is not validated by opening it in Excel in CI. The tests check that every rewritten part is well-formed XML and that `parseExcel` reads the result.
