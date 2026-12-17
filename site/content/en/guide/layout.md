---
title: Lay out sheets
description: Several sheets, merged cells, frozen panes, column widths, row heights, hidden rows and columns, filters and links.
group: Guide
groupOrder: 2
order: 3
---

# Lay out sheets

Everything about where things sit on a sheet lives in the sheet's `options` and a few sibling fields. This page covers the whole set, in the order you usually need it.

## Several sheets

Pass one object per sheet. The sheet's name and visibility go in `options`.

```ts title="two-sheets.ts"
import { ExcelWriter } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const header = { background: '#4472C4', bold: true, color: '#FFFFFF' };

const sales: ExcelData = {
  data: [
    ['Product', 'Price', 'Quantity', 'Total'],
    ['Laptop', 999.99, 5, { formula: 'B2*C2' }],
    ['Mouse', 29.99, 20, { formula: 'B3*C3' }],
  ],
  styles: { '0-0': header, '0-1': header, '0-2': header, '0-3': header },
  options: { name: 'Sales Report', freezePane: { row: 1 }, autoWidth: true },
};

const timeline: ExcelData = {
  data: [
    ['Event', 'Date'],
    ['Launch', new Date(2024, 6, 15)],
  ],
  options: { name: 'Timeline', autoWidth: true },
};

const bytes = new ExcelWriter({ creator: 'My App' }).createWorkbookBuffer([sales, timeline]);
```

A sheet name must be 1 to 31 characters, with none of `\ / ? * [ ] :` and no control characters, no apostrophe at either end, not `History` (Excel reserves it) and unique when case is ignored. A workbook needs at least one sheet and at least one visible sheet. The writers throw otherwise.

Hide a sheet with `state: 'hidden'` or `state: 'veryHidden'`.

## Merge cells

List ranges in `mergeCells`. Put the value in the top-left cell.

```ts title="merged-title.ts"
import type { ExcelData } from 'excel-bridge';

const quarterly: ExcelData = {
  data: [
    ['Q1 2024 Sales Report', '', '', ''],
    ['Product', 'January', 'February', 'March'],
    ['Laptops', 45000, 52000, 48000],
    ['Accessories', 12000, 15000, 13500],
  ],
  styles: { '0-0': { background: '#5B9BD5', bold: true, color: '#FFFFFF' } },
  mergeCells: ['A1:D1'],
  options: { name: 'Quarterly Report', freezePane: { row: 2 } },
};
```

## Freeze panes and widths

`freezePane: { row: 2 }` keeps the first two rows in view, and `col` freezes columns the same way. For widths, choose one of two options:

- `autoWidth: true` measures the text and sizes each column, within sensible bounds.
- `columnWidths: [24, 12, 12, 12]` sets exact widths in character units. It takes precedence over `autoWidth`.

## Row heights, hidden rows and hidden columns

```ts title="row-layout.ts"
import type { ExcelData } from 'excel-bridge';

const layout: ExcelData = {
  data: [
    ['Title'],
    ['Row 2'],
    ['Row 3'],
    ['Row 4'],
  ],
  options: {
    rowHeights: { 0: 28 },
    hiddenRows: [2],
    hiddenColumns: [3],
  },
};
```

- `rowHeights` maps zero-based row indexes to heights in points, above 0 and at most 409.5. A row without a height keeps Excel's default.
- `hiddenRows` and `hiddenColumns` list zero-based indexes. A hidden column without a width is written with width `9.140625`.
- All three work in the [streaming writer](../streaming/) and on a [`Workbook`](../workbook/) through `setRowHeight`, `setRowHidden` and `setColumnHidden`.

> [!LIMIT]
> The default row height and the default column width are not written or kept. Outline levels are: see [Outline groups](#outline-groups).

## Filter dropdowns

`options.autoFilter` adds filter dropdowns to a header row. Cover the data rows too, the way Excel saves a filter.

```ts title="filter.ts"
import type { ExcelData } from 'excel-bridge';

const rows = [
  ['Region', 'Rep', 'Revenue'],
  ['North', 'Ann', 1200],
  ['South', 'Bob', 480],
];

const filtered: ExcelData = {
  data: rows,
  options: { freezePane: { row: 1 }, autoFilter: { range: `A1:C${rows.length}` } },
};
```

A sheet holds one filter. The writer also adds the hidden `_xlnm._FilterDatabase` name that Excel writes for a filter. Filter criteria and sort state are not written or read, so a file written by `ExcelWriter` opens with every row visible unless you pass `hiddenRows`.

## Hyperlinks

Attach links through a sheet's `hyperlinks` array. The cell keeps the text from `data`; the link sets where a click goes. The `hyperlink` builders cover the three kinds.

```ts title="links.ts"
import { ExcelWriter, hyperlink } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Resource', 'Contact', 'Details'],
      ['Docs', 'Email the team', 'See Q1'],
    ],
    hyperlinks: [
      hyperlink.url('A2', 'https://example.com/docs', { tooltip: 'Open the docs' }),
      hyperlink.email('B2', 'team@example.com', { subject: 'Report question' }),
      hyperlink.internal('C2', 'Q1 Sales', 'A1'),
    ],
    options: { name: 'Links' },
  },
  { data: [['Q1']], options: { name: 'Q1 Sales' } },
]);
```

A link is also a plain object: `{ range: 'A2', url: 'https://…' }` or `{ range: 'C2', location: "'Q1 Sales'!A1" }`, with optional `tooltip` and `display`. A leading `#` in `location` is dropped.

- **Look:** the first cell of each link gets Excel's hyperlink colour (`#0563C1`) and an underline. A `color` or `underline` in that cell's own style wins, each on its own.
- **Allowed URLs:** `http:`, `https:` and `mailto:`, with spaces and quotes percent-encoded. Anything else throws, because exports often carry user data and `file:` links or custom protocol handlers are not safe to click.
- **Limits:** one link per range, 65,530 links per sheet and 2,079 characters per address.

## Outline groups

`rowOutlineLevels` and `columnOutlineLevels` map zero-based indexes to an outline level from 1 to 7. Excel shows the group buttons in the margin; combine them with `hiddenRows` or `hiddenColumns` to write a collapsed group.

```ts title="outline.ts"
import type { ExcelData } from 'excel-bridge';

const outline: ExcelData = {
  data: [['Region', 'Sales'], ['North', 10], ['South', 12], ['Total', 22]],
  options: {
    rowOutlineLevels: { 1: 1, 2: 1 },
    columnOutlineLevels: { 1: 1 },
  },
};
```

## Sheet view

`view` sets how the sheet opens. Build it with `sheetView()`, which takes `tabColor` (a hex colour), `rightToLeft`, `showGridLines: false` and `zoom` (10 to 400), checks them and returns what the writer needs.

> [!NOTE]
> `sheetView`, `pageSetup` and `definedNames` are separate imports so that a bundle that does not use them stays small: on top of `ExcelWriter` they add about 0.2, 1.0 and 0.4 KB min+gzip. A plain object in their place throws, with a message that names the helper.

```ts title="view.ts"
import { sheetView } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const report: ExcelData = {
  data: [['Summary']],
  options: { view: sheetView({ tabColor: '#1F6FEB', showGridLines: false, zoom: 90 }) },
};
```

## Printing

`pageSetup` holds the print settings Excel keeps per sheet. Build it with `pageSetup()`.

```ts title="print.ts"
import { pageSetup } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const printable: ExcelData = {
  data: [['Item', 'Qty'], ['Pens', 4]],
  options: {
    pageSetup: pageSetup({
      orientation: 'landscape',
      paperSize: 'a4',
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.5, right: 0.5 },
      header: '&CQuarterly report',
      footer: 'Page &P of &N',
      printArea: 'A1:B40',
      printTitleRows: '1:1',
    }),
  },
};
```

| Field | Value |
| --- | --- |
| `orientation` | `'portrait'` or `'landscape'`. |
| `paperSize` | `'letter'`, `'tabloid'`, `'legal'`, `'a3'`, `'a4'`, `'a5'` or an Excel paper code from 1 to 118. |
| `scale` | 10 to 400 percent. |
| `fitToWidth`, `fitToHeight` | Pages wide and tall. `0` means as many as needed. Setting either turns on fit to page. |
| `margins` | `left`, `right`, `top`, `bottom`, `header` and `footer` in inches. Missing sides use Excel's defaults. |
| `horizontalCentered`, `verticalCentered`, `printGridLines` | `boolean`. |
| `header`, `footer` | Excel header codes such as `&L`, `&C`, `&R`, `&P` and `&N`, up to 255 characters. |
| `printArea` | A range, or several separated by commas. |
| `printTitleRows`, `printTitleColumns` | Rows or columns to repeat on every page, such as `'1:2'` or `'A:B'`. |

## Defined names

Pass `definedNames([...])` to the `ExcelWriter` constructor, or to `createExcelWorkbookStream`, to name a range or a formula. A name with `sheet` is local to that sheet, and a sheet that does not exist throws when the file is written.

```ts title="names.ts"
import { ExcelWriter, definedNames } from 'excel-bridge';

const bytes = new ExcelWriter({
  definedNames: definedNames([
    { name: 'TaxRate', refersTo: 'Rates!$B$2' },
    { name: 'Lines', refersTo: 'Invoice!$A$2:$D$40', sheet: 'Invoice' },
  ]),
}).createWorkbookBuffer([
  { data: [['Rate', 0.21]], options: { name: 'Rates' } },
  { data: [['Item', 'Qty', 'Price', 'Total']], options: { name: 'Invoice' } },
]);
```

A name starts with a letter, `_` or `\`, uses letters, digits, `_`, `.`, `\` and `?`, and must not look like a cell reference such as `A1` or `R1C1`. A name appears once per scope, case-insensitively. `ParsedWorkbook.definedNames` returns the names a file has; print areas and print titles come back in each sheet's `pageSetup` instead.
