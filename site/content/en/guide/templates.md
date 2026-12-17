---
title: Fill a template
description: Fill placeholders or patch cells in an existing .xlsx and keep its images, charts, pivots, print setup and styles.
group: Guide
groupOrder: 2
order: 7.5
---

# Fill a template

`fillTemplate` and `patchWorkbook` change cell values in an existing `.xlsx` and copy every other part of the file through unchanged. A template made in Excel keeps its logos, charts, pivot tables, comments, Excel tables, defined names, print setup, themes, macros and styles.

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
- The block overwrites the cells under it. It does not insert rows, so leave enough empty rows below it.
- Two placeholders that would fill the same cell throw `INVALID_INPUT`.
- An empty array clears the placeholder cell.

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

## What changes in the file

- Only the worksheets with edits are rewritten, and only the edited `<c>` and `<row>` elements change. Everything else in those sheets, including elements this library does not know, stays byte for byte.
- `xl/workbook.xml` gets `fullCalcOnLoad="1"` on `<calcPr>`, so Excel recalculates every formula when it opens the file.
- `xl/calcChain.xml` is removed, with its entry in `[Content_Types].xml` and its relationship in `xl/_rels/workbook.xml.rels`. Excel rebuilds it.
- Every other part is copied through with the same content. The zip itself is written again, so the compressed bytes and timestamps differ.
- A formula you set has no stored value unless you give it a `result`. Other formulas keep the value the file stored until Excel recalculates.
- When no placeholder matches, nothing is edited and every part keeps its content.

> [!LIMIT]
> A cell that holds a shared formula other cells use, or that sits inside an array formula or a data table, throws `UNSUPPORTED`, because editing it would break those formulas. A cell that only follows a shared formula can be edited and becomes a plain value.

> [!NOTE]
> The output is not validated by opening it in Excel in CI. The tests check that every rewritten part is well-formed XML and that `parseExcel` reads the result.
