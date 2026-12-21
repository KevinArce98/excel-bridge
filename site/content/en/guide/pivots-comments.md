---
title: Pivot tables and threaded comments
description: Add pivot tables that summarise a range of the workbook, and Excel 365 threaded comments with replies, read them back and keep them in a Workbook.
group: Guide
groupOrder: 2
order: 4.8
---

# Pivot tables and threaded comments

`pivotTable()` and `threadedComment()` prepare a feature for the writer and carry its code with them, so a bundle that does not import them stays as small as before. Each one is read back when you pass its reader helper, as shown in [Read pivot tables and threaded comments](#read-pivot-tables-and-threaded-comments), and kept by a [`Workbook`](../workbook/) round trip when you pass its workbook part.

```ts title="pivot-report.ts"
import { ExcelWriter, note, pivotTable, threadedComment } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Region', 'Product', 'Year', 'Sales'],
      ['North', 'Laptop', 2024, 1200],
      ['South', 'Laptop', 2024, 900],
      ['North', 'Phone', 2025, 650],
      ['South', 'Phone', 2025, 700],
    ],
    options: { name: 'Data' },
  },
  {
    data: [],
    pivotTables: [
      pivotTable({
        name: 'SalesByRegion',
        source: 'Data!A1:D5',
        target: 'A3',
        rows: ['Region'],
        columns: ['Year'],
        filters: ['Product'],
        values: [{ field: 'Sales', summarize: 'sum', numberFormat: '#,##0' }],
      }),
    ],
    threadedComments: [
      threadedComment('H1', {
        author: 'Ana',
        text: 'Do these include returns?',
        replies: [{ author: 'Ben', text: 'No, returns are on their own sheet.' }],
        resolved: true,
      }),
    ],
    notes: [note('H3', 'Figures in EUR')],
    options: { name: 'Summary' },
  },
]);
```

## Add a pivot table

`pivotTable(options)` adds a pivot table to a sheet's `pivotTables` list. It summarises a range of another sheet, or of the same one, written in the same call.

| Option | Value | Effect |
| --- | --- | --- |
| `name` | `string` | Required. 1 to 255 characters, unique on its sheet. |
| `source` | `'Sheet!A1:D100'` | Required. A range on a sheet of the workbook, with the sheet name quoted when it has spaces: `"'Sales 2024'!A1:D9"`. Its first row is the header. |
| `target` | `'A3'` | Required. The top-left cell of the pivot table. |
| `rows` | `string[]` | Required, at least one field. The fields listed down the left, outer first. |
| `columns` | `string[]` | Fields listed across the top, outer first. |
| `values` | `PivotValueField[]` | Required, at least one. What to summarise. |
| `filters` | `string[]` | Fields shown as report filters above the table, set to `(All)`. |
| `style` | `PivotStyleLight1`–`28`, `PivotStyleMedium1`–`28`, `PivotStyleDark1`–`28` | Default `PivotStyleLight16`, Excel's own. |
| `showGrandTotals` | `boolean` | Default `true`. `false` hides both the grand total row and column. |

A field is a header cell of the source, named by its exact text. Every header cell must be text, and two headers cannot share a name, ignoring case. A field goes in only one of `rows`, `columns` and `filters`, but it can also be summarised in `values`.

Each entry of `values` is `{ field, summarize?, name?, numberFormat? }`:

- **`summarize`** is `sum` (the default), `count`, `average`, `max`, `min`, `product`, `countNums`, `stdDev`, `stdDevp`, `var` or `varp`, Excel's names. `count` counts every value that is not blank, and `countNums` only numbers.
- **`name`** is the caption. The default is Excel's, such as `Sum of Sales`. `count` and `countNums` both default to `Count of …`, so name one of them when you use both. A caption cannot repeat another value's caption or a field name, ignoring case, because Excel refuses both.
- **`numberFormat`** formats the summarised values, in the cells and in the pivot table, so Excel keeps it when it refreshes.

### How the table is laid out

The writer lays the pivot table out the way Excel does by default, in the compact form:

- The row fields share one column, headed `Row Labels`. An inner field is indented under the outer one, and the outer item's row shows its subtotal.
- Column fields run across the top under `Column Labels`. An outer column field gets a `Total` column after each of its items.
- Several values sit side by side, as Excel's `Σ Values` field placed last among the columns.
- Items are sorted ascending: numbers and dates, then text ignoring case, then `FALSE` and `TRUE`, then errors, and blanks last as `(blank)`. Text that differs only in case is one item, as in Excel.
- Filters take one row each from `target` down, showing the field and `(All)`. The table starts two rows below the last filter.

The writer computes every summary and writes it, with the labels, into the sheet's cells, so the numbers are there for any program that reads the file. It also stores the source rows in the pivot cache and marks the cache to refresh when the file opens, so Excel recomputes the table from the source as it loads.

A sum, average or other summary of a group that holds an error value is that error; `count` and `countNums` still count. A group whose values are all blank shows an empty cell, and an average or variance with too few numbers shows `#DIV/0!`.

> [!NOTE]
> The cells under a pivot table belong to it. Leave the area empty: the writer throws instead of overwriting a value.

The writer throws `INVALID_INPUT`, instead of letting Excel repair the file, when:

- the source sheet is not in the workbook, a header cell is empty or not text, or two headers share a name,
- a field is not in the header, or is listed twice among `rows`, `columns` and `filters`,
- a value's caption repeats another caption or a field name,
- the area the table needs, filters included, has a value in it, or overlaps merged cells, an Excel table, the sheet's `autoFilter` or another pivot table,
- two pivot tables on one sheet share a name, or the table does not fit on the sheet.

Not written: filter selections (every item is shown), calculated fields, grouped dates, "Show Values As", other sort orders, the tabular and outline forms, and sources that are an Excel table, a defined name or an external connection. The [streaming writer](../streaming/) does not take pivot tables.

## Add threaded comments

`threadedComment(cell, options)` puts an Excel 365 comment thread on one cell for a sheet's `threadedComments` list. A thread has a first comment and its replies, and people can reply to it and resolve it in Excel.

| Option | Value | Effect |
| --- | --- | --- |
| `author` | `string` | Required. The name Excel shows. |
| `text` | `string` | Required. Plain text, up to 32,767 characters. |
| `date` | `Date` | When it was written. Default: when `threadedComment()` runs. |
| `replies` | `{ author, text, date? }[]` | The replies, in order. A reply without a `date` takes the thread's. |
| `resolved` | `boolean` | Marks the thread resolved. |

```ts title="comments.ts"
import { ExcelWriter, threadedComment } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [['Budget', 1200]],
    threadedComments: [
      threadedComment('B1', {
        author: 'Ana',
        text: 'Can we lower this?',
        date: new Date('2025-03-01T09:00:00Z'),
        replies: [{ author: 'Ben', text: 'Not this quarter.' }],
      }),
    ],
  },
]);
```

- **People** are written once for the workbook, one per author name. Their ids come from the name, so the same names give the same ids in every file. They are not linked to an account.
- **Dates** are kept to the hundredth of a second and stored in UTC.
- **Older versions of Excel** see a classic note on the cell that starts with `[Threaded comment]` and lists the comment and its replies. The writer adds it for them, as Excel does. On a sheet that also has [notes](../notes-tables/#add-notes), both go into the same comments part.
- **Errors:** a range instead of one cell, a thread and a note on the same cell, two threads on one cell, an empty author, or text over 32,767 characters throws `INVALID_INPUT`.

Mentions, rich text inside a comment and the people's account details are not written.

## Read pivot tables and threaded comments

The reader leaves both out unless you ask for them, so `ExcelReader` stays small. Pass `readPivotTables()` as `pivotTables` and `readThreadedComments()` as `threadedComments`.

```ts title="read-pivots-comments.ts"
import {
  ExcelWriter,
  parseExcel,
  pivotTable,
  readPivotTables,
  readThreadedComments,
  threadedComment,
} from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Item', 'Qty'],
      ['Laptop', 2],
      ['Phone', 5],
    ],
    options: { name: 'Stock' },
  },
  {
    data: [],
    pivotTables: [
      pivotTable({ name: 'Qty', source: 'Stock!A1:B3', target: 'A1', rows: ['Item'], values: [{ field: 'Qty' }] }),
    ],
    threadedComments: [threadedComment('D1', { author: 'Ana', text: 'Counted on Monday' })],
  },
]);

const sheet = parseExcel(bytes, {
  pivotTables: readPivotTables(),
  threadedComments: readThreadedComments(),
}).sheets[1];
console.log(sheet.pivotTables?.[0].range, sheet.threadedComments?.[0].author);
```

- **`sheet.pivotTables`** lists `{ name, source, target, rows, columns, values, filters, style?, showGrandTotals?, range }`, with each value's `summarize` and `name` filled in and its `numberFormat` when it has one. `range` is the area the table covered when the file was saved, filters included. A pivot table whose cache is not a worksheet range is skipped; one whose source is an Excel table or a defined name is read with that name as `source`. Page field selections, calculated fields, grouping and layout options are not read.
- **`sheet.threadedComments`** lists `{ cell, author, text, date?, replies?, resolved? }`, with each reply as `{ author, text, date? }`. The author is the person's display name, or an empty string when the file does not name them.
- With `readNotes()`, the `[Threaded comment]` notes that Excel writes for older versions are left out of `sheet.notes`, so each comment is listed once.

## Keep them in a Workbook

Pass `pivotTables: workbookPivotTables()` and `threadedComments: workbookThreadedComments()` to `Workbook.create`, `fromBuffer` or `fromFile`, and the workbook reads pivot tables and threaded comments when it loads a file and writes them again when it saves. Use `getPivotTables`, `addPivotTable` and `removePivotTable`, and `getThreadedComments`, `setThreadedComment` and `removeThreadedComment`, to change them. Without its part, a loaded workbook drops that feature, `addPivotTable` and `setThreadedComment` throw `INVALID_INPUT`, and the getters return `[]`. See [Optional parts](../workbook/#optional-parts).

```ts title="workbook-pivots.ts"
import { Workbook, workbookPivotTables, workbookThreadedComments } from 'excel-bridge';

const wb = Workbook.create({
  pivotTables: workbookPivotTables(),
  threadedComments: workbookThreadedComments(),
});
wb.addSheet('Data', [
  ['Region', 'Sales'],
  ['North', 1200],
  ['South', 900],
]);
wb.addSheet('Summary');
wb.addPivotTable('Summary', {
  name: 'ByRegion',
  source: 'Data!A1:B3',
  target: 'A1',
  rows: ['Region'],
  values: [{ field: 'Sales' }],
});
wb.setThreadedComment('Summary', 'D1', { author: 'Ana', text: 'Check South' });
const bytes = wb.toBuffer();
```

- A loaded pivot table is kept when its source is a range of a sheet in the workbook whose header has its fields, and the writer can lay it out at its place. Its cells are cleared when the file loads, so `getCellValue` returns `null` there, and written again from the source data when you save, so the totals follow your edits. A pivot table the writer cannot rebuild is written back as it was, with its cache, when the workbook has `unknownParts: workbookUnknownParts()`, and dropped without it, when its cells stay as plain values. Slicers and timelines on a pivot table the writer rebuilds are dropped.
- Renaming the source sheet updates `source`, and removing it removes the pivot tables that read from it. Inserting or deleting rows and columns moves the source range and the target, and removes a pivot table whose whole source range or target cell is deleted.
- Threaded comments move with their cells, like notes. `setThreadedComment` replaces the thread on that cell, and throws when the cell has a note.
