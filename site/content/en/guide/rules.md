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
| `dataBar` | `color?`, `min?`, `max?`, `showValue?`, and the [Excel 2010 options](#excel-2010-data-bars-and-icon-sets) | Draws a bar in each cell, its length set by the value between `min` and `max`. |
| `iconSet` | `iconSet`, `thresholds?`, `reverse?`, `showValue?`, `icons?` | Shows an icon for the band each value falls in. |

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
- Plain objects are written in the Excel 2007 format: a data bar has a gradient fill and no negative-value axis. The Excel 2010 options in the next section need `dataBar()` or `iconSet()`.

### Excel 2010 data bars and icon sets

`dataBar(range, options?)` and `iconSet(range, options)` build the same rules as the objects above and add the options Excel 2010 introduced: solid bars, borders, negative values, bar direction and length, the `3Stars`, `3Triangles` and `5Boxes` icon sets and a chosen icon per band. Like [`table()`](../notes-tables/#add-excel-tables), each helper carries the code that writes its options, so a bundle that does not import them stays as small as before.

```ts title="excel-2010-rules.ts"
import { ExcelWriter, dataBar, iconSet } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [['Change', 'Score', 'Trend'], [12, 3, 5], [-8, 1, -2], [4, 2, 0]],
    conditionalFormats: [
      dataBar('A2:A4', {
        color: '#5B9BD5',
        gradient: false,
        borderColor: '#1F4E79',
        negativeFillColor: '#C00000',
        axisPosition: 'middle',
        min: { type: 'autoMin' },
        max: { type: 'autoMax' },
      }),
      iconSet('B2:B4', { iconSet: '3Stars' }),
      iconSet('C2:C4', {
        iconSet: '3Arrows',
        icons: [
          { set: '3Arrows', index: 0 },
          { set: 'NoIcons', index: 0 },
          { set: '3Triangles', index: 2 },
        ],
      }),
    ],
  },
]);
```

| Option | Value | Effect |
| --- | --- | --- |
| `gradient` | `boolean` | `false` fills the bar with a solid colour. |
| `borderColor` | colour | Draws a border around the bar. |
| `negativeFillColor` | colour | The bar colour for negative values. Default red, `#FF0000`. |
| `negativeBorderColor` | colour | The border colour for negative values, with `borderColor`. Default red. |
| `axisColor` | colour | The axis between negative and positive bars. Default black. |
| `axisPosition` | `'automatic'`, `'middle'` or `'none'` | Where the axis goes: by the values, in the middle of the cell, or nowhere, which draws negative bars like positive ones. Default `'automatic'`. |
| `direction` | `'context'`, `'leftToRight'` or `'rightToLeft'` | The direction of the bars. Default `'context'`, the sheet's direction. |
| `minLength`, `maxLength` | whole numbers, 0 to 100 | The shortest and longest bar, in percent of the cell width. Default 10 and 90; Excel's own new bars use 0 and 100. |
| `min`, `max` | also `{ type: 'autoMin' }` and `{ type: 'autoMax' }` | Excel's "Automatic": the bars start at zero unless the values go below it. |
| `icons` | one `{ set, index }` per band | The icon of each band: `index` counts from 0 within `set`, lowest band first. `{ set: 'NoIcons', index: 0 }` shows no icon. |

- **Writing:** the 2007 rule is written as before, with a link to the Excel 2010 rule in the worksheet's extension list, the way Excel writes it. An icon set that only Excel 2010 has, or one with `icons`, is written only in the extension list. `showValue: false` is Excel's "Show icon only" or "Show bar only".
- **Older programs** that ignore the extension list draw the 2007 rule: a gradient bar from `min` to `max`, and no rule for the newer icon sets.
- **Plain objects** with one of these options, or with an Excel 2010 icon set, throw `INVALID_INPUT` in `ExcelWriter`: create them with the helper.
- **Errors:** an invalid colour, a length outside 0 to 100, `minLength` above `maxLength`, `negativeBorderColor` without `borderColor`, `autoMax` as `min` or `autoMin` as `max`, or an `icons` entry that names an unknown set or an index past its last icon throws `INVALID_INPUT`.

Pass `formatExtensions: readFormatExtensions()` to the reader to read these options back. Without it, the reader returns the 2007 rule of a data bar and skips a rule that only the extension list holds.

```ts title="read-excel-2010-rules.ts"
import { ExcelWriter, dataBar, parseExcel, readFormatExtensions } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  { data: [[1], [2]], conditionalFormats: [dataBar('A1:A2', { gradient: false })] },
]);
const rules = parseExcel(bytes, { formatExtensions: readFormatExtensions() }).sheets[0]
  .conditionalFormats;
console.log(rules);
```

The reader leaves out values equal to their defaults, reads a negative colour that follows the positive bar as that colour, and keeps the rules in priority order. Pass the rules it returns to `dataBar()` or `iconSet()` to write them again; a [`Workbook`](../workbook/) loaded with `formatExtensions: workbookFormatExtensions()` does this for you.

> [!LIMIT]
> A `Workbook` keeps `cellValue`, `expression`, `colorScale`, `dataBar` and `iconSet` rules when it loads a file and drops every other rule type. It keeps the Excel 2010 options of data bars and icon sets with [`formatExtensions: workbookFormatExtensions()`](../workbook/#optional-parts), and saves them without those options otherwise. Rules stored only in the Excel 2010 extension list that it does not model, such as rules that point at another sheet, are written back as they were with `unknownParts: workbookUnknownParts()`. The [streaming writer](../streaming/) does not write conditional formats.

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
