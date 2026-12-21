---
title: Add rules
description: Conditional formatting that reacts to values and formulas, and data validation that limits what people can type.
group: Guide
groupOrder: 2
order: 4
---

# Add rules

Two features change how a sheet behaves after it is written: conditional formatting restyles cells by what they hold, and data validation limits what can be typed into them.

## Conditional formatting

Attach `conditionalFormats` to a sheet to highlight cells by value, by formula, with a colour scale, with data bars or with icons.

```ts title="conditional-formats.ts"
import { ExcelWriter } from 'excel-bridge';
import type { ConditionalFormat } from 'excel-bridge';

const conditionalFormats: ConditionalFormat[] = [
  {
    type: 'cellValue',
    range: 'C2:C4',
    operator: 'lessThan',
    value: 10,
    style: { background: '#FFC7CE', color: '#9C0006' },
  },
  {
    type: 'expression',
    range: 'A2:D4',
    formula: '$D2="Out of Stock"',
    style: { background: '#FFE6E6', bold: true },
  },
  {
    type: 'colorScale',
    range: 'B2:B4',
    colors: ['#F8696B', '#FFEB84', '#63BE7B'],
  },
];

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Product', 'Price', 'Stock', 'Status'],
      ['Laptop', 999.99, 15, 'Available'],
      ['Mouse', 29.99, 5, 'Low Stock'],
      ['Keyboard', 79.99, 0, 'Out of Stock'],
    ],
    conditionalFormats,
  },
]);
```

| Type | Fields | What it does |
| --- | --- | --- |
| `cellValue` | `operator`, `value`, `value2?`, `style` | Compares each cell with a value. `between` and `notBetween` use `value2`. A number or a string is compared as written; `{ formula: '$B$1' }` compares with a cell or a formula. |
| `expression` | `formula`, `style` | Styles the range where the formula is true. |
| `colorScale` | `colors` (two or three) | Shades numbers from the lowest to the highest value. |
| `dataBar` | `color?`, `min?`, `max?`, `showValue?` | Draws a bar in each cell, its length set by the value between `min` and `max`. |
| `iconSet` | `iconSet`, `thresholds?`, `reverse?`, `showValue?` | Shows an icon for the band each value falls in. |

Operators are `greaterThan`, `greaterThanOrEqual`, `lessThan`, `lessThanOrEqual`, `equal`, `notEqual`, `between` and `notBetween`. A rule's `style` takes `background`, `color`, `bold` and `italic`.

### Data bars and icon sets

```ts title="bars-and-icons.ts"
import type { ConditionalFormat } from 'excel-bridge';

const rules: ConditionalFormat[] = [
  { type: 'dataBar', range: 'B2:B20', color: '#63BE7B' },
  {
    type: 'dataBar',
    range: 'C2:C20',
    min: { type: 'num', value: 0 },
    max: { type: 'percentile', value: 90 },
    showValue: false,
  },
  { type: 'iconSet', range: 'D2:D20', iconSet: '3Arrows' },
  {
    type: 'iconSet',
    range: 'E2:E20',
    iconSet: '4Rating',
    reverse: true,
    thresholds: [
      { type: 'num', value: 0 },
      { type: 'num', value: 2 },
      { type: 'num', value: 3 },
      { type: 'formula', value: '$H$1' },
    ],
  },
];
```

- **Thresholds** are `{ type: 'min' }`, `{ type: 'max' }`, or `{ type, value }` with `type` `num`, `percent`, `percentile` or `formula`. A string `value` is a formula, such as `'$H$1'`.
- **Data bars** go from `min` (default `{ type: 'min' }`) to `max` (default `{ type: 'max' }`) in `color` (default `#638EC6`). `showValue: false` shows only the bar.
- **Icon sets** are `3Arrows`, `3ArrowsGray`, `3Flags`, `3TrafficLights1`, `3TrafficLights2`, `3Signs`, `3Symbols`, `3Symbols2`, `4Arrows`, `4ArrowsGray`, `4RedToBlack`, `4Rating`, `4TrafficLights`, `5Arrows`, `5ArrowsGray`, `5Rating` and `5Quarters`. `thresholds` has one entry per icon, the first number in the name; the first entry is the lowest band's floor. Without it the bands are even percentages, such as 0, 33 and 67. `reverse` flips the icon order.
- Both are written in the Excel 2007 format, without the Excel 2010 extensions: a data bar has a gradient fill and no negative-value axis, and the newer icon sets, such as `3Stars`, are not available.

> [!LIMIT]
> A `Workbook` keeps `cellValue`, `expression`, `colorScale`, `dataBar` and `iconSet` rules when it loads a file and drops every other rule type. The [streaming writer](../streaming/) does not write conditional formats.

## Data validation

Use the typed `dataValidation` builders instead of writing raw rule strings. Each returns a `CellValidation` for a sheet's `validations` array, or for `Workbook.addValidation`.

```ts title="validation.ts"
import { ExcelWriter, dataValidation } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [['Status', 'Priority', 'Score', 'Due']],
    validations: [
      dataValidation.list('A2:A100', ['Open', 'In Progress', 'Done']),
      dataValidation.wholeNumber('B2:B100', 'between', 1, 5),
      dataValidation.decimal('C2:C100', 'greaterThanOrEqual', 0),
      dataValidation.dateBetween('D2:D100', new Date(2024, 0, 1), new Date(2024, 11, 31)),
    ],
  },
]);
```

The builders are `list(range, values)`, `wholeNumber`, `decimal` and `textLength` (each `(range, operator, value, value2?)`), and `dateBetween(range, start, end)`. The operators are the same eight as above. `list` throws when an option contains a comma, or when the options take more than 255 characters together, Excel's limit for an inline list; put such options in cells and pass a range formula such as `formula1: '$Z$1:$Z$80'`.

Rules of type `time` and `custom` are written from plain objects: `{ range, type: 'custom', formula1: 'ISNUMBER(A1)' }`.

> [!NOTE]
> Every saved rule is written to show both the input and the error message and to reject bad entries. The message text and the error style (stop, warning, information) are not written or kept.
