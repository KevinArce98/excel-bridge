---
title: Edit a workbook
description: Build a workbook with Workbook, or load one, change cells, styles and layout, and save it back.
group: Guide
groupOrder: 2
order: 7
---

# Edit a workbook

`Workbook` builds a workbook, or loads one, edits it and saves it back, without rebuilding sheet data by hand. It rebuilds cells, styles and layout from what the library models. Charts, pivot tables, threaded comments, the Excel 2010 options of data bars and icon sets, and the parts of a loaded file the library does not model, such as shapes, sparklines, slicers, macros and the theme, are [optional parts](#optional-parts) you pass when you load or create the workbook, so a `Workbook` that does not need them stays small.

```ts title="workbook.ts"
import fs from 'node:fs';
import { Workbook } from 'excel-bridge';

const wb = Workbook.create();
wb.addSheet('Sales', [
  ['Product', 'Price', 'Qty'],
  ['Laptop', 999.99, 5],
]);
wb.setCellStyle('Sales', 0, 0, { bold: true, background: '#4472C4', color: '#FFFFFF' });
wb.setFreezePane('Sales', { row: 1 });
wb.setMetadata({ creator: 'My App', title: 'Sales Report' });
fs.writeFileSync('sales.xlsx', wb.toBuffer());

const existing = Workbook.fromBuffer(fs.readFileSync('sales.xlsx'));
existing.setCellValue('Sales', 1, 1, 899.99);
const blob = existing.toBlob();
```

Load with `Workbook.fromBuffer(buffer)`, or `await Workbook.fromFile(file)` in the browser. Both take the same [reader limits](../errors/) as `ExcelReader`, and the [optional parts](#optional-parts). Save with `toBuffer()` or `toBlob()`.

## Optional parts

Pass a part to `Workbook.fromBuffer`, `fromFile` or `Workbook.create` to keep a feature. Each part carries the code for its feature, so a bundle that does not import its helper does not grow.

| Key | Helper | What it keeps |
| --- | --- | --- |
| `charts` | `workbookCharts()` | Charts anchored to cells, written again with `chart()` or copied as they were (see [Keep charts in a Workbook](../charts/#keep-charts-in-a-workbook)) |
| `pivotTables` | `workbookPivotTables()` | Pivot tables over a range of the workbook, and `addPivotTable` (see [Keep them in a Workbook](../pivots-comments/#keep-them-in-a-workbook)) |
| `threadedComments` | `workbookThreadedComments()` | Threaded comments with their replies, and `setThreadedComment` |
| `formatExtensions` | `workbookFormatExtensions()` | The Excel 2010 options of data bars and icon sets, such as the bar direction, the axis and icon sets like `3Stars` (see [Excel 2010 data bars and icon sets](../rules/#excel-2010-data-bars-and-icon-sets)) |
| `unknownParts` | `workbookUnknownParts()` | The parts the library does not model, such as shapes, sparklines, slicers, macros and the theme (see [What a round trip keeps](#what-a-round-trip-keeps)) |

```ts title="parts.ts"
import fs from 'node:fs';
import {
  Workbook,
  workbookCharts,
  workbookFormatExtensions,
  workbookPivotTables,
  workbookThreadedComments,
  workbookUnknownParts,
} from 'excel-bridge';

const everything = Workbook.fromBuffer(fs.readFileSync('sales.xlsx'), {
  charts: workbookCharts(),
  pivotTables: workbookPivotTables(),
  threadedComments: workbookThreadedComments(),
  formatExtensions: workbookFormatExtensions(),
  unknownParts: workbookUnknownParts(),
});
fs.writeFileSync('copy.xlsx', everything.toBuffer());

const report = Workbook.create({ threadedComments: workbookThreadedComments() });
report.addSheet('Sales', [['Region', 'Sales'], ['North', 120]]);
report.setThreadedComment('Sales', 'B2', { author: 'Ana', text: 'Check this total' });
```

Without a part, loading drops its feature: a chart, a pivot table or a threaded comment is not read, a data bar or an icon set is saved without its Excel 2010 options, and an icon set that only Excel 2010 knows, such as `3Stars`, is dropped. A pivot table's cells keep their values. `addPivotTable` and `setThreadedComment` throw `INVALID_INPUT` without their part, with a message that names the helper. `getPivotTables` and `getThreadedComments` return `[]`, and `removePivotTable` and `removeThreadedComment` do nothing. A data bar or an icon set made with [`dataBar()` or `iconSet()`](../rules/#excel-2010-data-bars-and-icon-sets) carries its Excel 2010 options with it and is written without the part.

## Methods

Rows and columns are zero-based, and sheets are addressed by name.

| Area | Methods |
| --- | --- |
| Sheets | `addSheet`, `renameSheet`, `removeSheet`, `getSheetNames`, `getSheetData`, `getSheetState`, `setSheetState` |
| Cells | `getCellValue`, `setCellValue`, `getCellStyle`, `setCellStyle` |
| Rows and columns | `insertRows`, `deleteRows`, `insertColumns`, `deleteColumns`, `duplicateRow` |
| Layout | `setMergeCells`, `setFreezePane`, `setColumnWidths`, `setAutoWidth`, `setRowHeight`/`getRowHeight`, `setRowHidden`/`isRowHidden`, `setColumnHidden`/`isColumnHidden`, `setRowOutlineLevel`/`getRowOutlineLevel`, `setColumnOutlineLevel`/`getColumnOutlineLevel` |
| View and print | `setSheetView`/`getSheetView`, `setPageSetup`/`getPageSetup` |
| Rules and links | `addValidation`, `addConditionalFormat`, `setAutoFilter`, `getAutoFilter`, `removeAutoFilter`, `setHyperlink`, `getHyperlinks`, `removeHyperlink` |
| Notes and tables | `setNote`, `getNotes`, `removeNote`, `addTable`, `getTables`, `removeTable`, `getTableStyles`, `setTableStyle`, `removeTableStyle` |
| Pivot tables and threaded comments | `addPivotTable`, `getPivotTables`, `removePivotTable`, `setThreadedComment`, `getThreadedComments`, `removeThreadedComment`, with their [parts](#optional-parts) |
| Protection | `setSheetProtection`/`getSheetProtection`, `setWorkbookProtection`/`getWorkbookProtection` (pass `null` to remove it) |
| Document | `getMetadata`, `setMetadata`, `setDefinedName`, `getDefinedNames`, `removeDefinedName` |
| Output | `toBuffer`, `toBlob`, `hasMacros` |

## Insert and delete rows and columns

`insertRows(sheet, index, count = 1)` inserts empty rows before row `index`, and `deleteRows(sheet, index, count = 1)` removes rows from `index` on. `insertColumns` and `deleteColumns` do the same with columns. `duplicateRow(sheet, index, count = 1)` inserts `count` copies of row `index` right below it.

```ts title="rows.ts"
import { Workbook } from 'excel-bridge';

const wb = Workbook.create();
wb.addSheet('Sales', [
  ['Item', 'Qty'],
  ['Laptop', 2],
  ['Total', { formula: 'SUM(B2:B2)' }],
]);
wb.duplicateRow('Sales', 1, 2);
wb.setCellValue('Sales', 2, 0, 'Dock');
wb.setCellValue('Sales', 3, 0, 'Cable');
wb.insertRows('Sales', 0);
console.log(wb.getCellValue('Sales', 5, 1));
```

The example prints `{ formula: 'SUM(B3:B5)' }`: the copies made the total cover rows 2 to 4, and the row inserted on top moved everything down by one.

The edit moves cells and styles and follows Excel's rules for everything that points at them:

- Formulas on every sheet that point at the edited sheet move with the cells, whether their parts are relative or absolute (`$`). A range that spans the inserted rows grows, and a range that loses rows shrinks.
- A reference to a deleted cell, or to a range whose rows are all deleted, becomes `#REF!`.
- Merged ranges, data validations, conditional formats and their formulas, hyperlinks and their in-workbook locations, the autofilter, defined names, the print area and print titles move or resize the same way. Ones whose cells are all deleted are removed, and a merged range left with one cell is removed.
- Row heights, hidden rows and columns, outline levels and column widths move with their rows and columns. Inserted rows and columns are empty and have no style.
- Images, charts, notes and threaded comments move with their cells. An image or chart that spans the inserted rows grows; one whose cells are all deleted is removed, and a note or a thread on a deleted cell is removed. Chart series ranges that point at the edited sheet move like formulas.
- A pivot table's source range moves and resizes like a formula range, and its target cell moves. One whose whole source range or target cell is deleted is removed.
- An Excel table grows when rows are inserted inside it or when its last row is duplicated, shrinks when body rows are deleted, and is removed when all its rows or columns are deleted. An edit that would delete its header or totals row, leave it without a body row, or insert or delete columns inside it throws `INVALID_INPUT` and changes nothing: remove the table first, or edit around it.
- The freeze pane stays where it is.

An insert that would push a cell with a value or a style past row 1,048,576 or column 16,384 throws `INVALID_INPUT`, as Excel refuses to push data off the sheet. An index outside the sheet, or a count below 1, throws `INVALID_INPUT` too.

`duplicateRow` copies the row's values, styles, height, hidden state and outline level, and the merged ranges and hyperlinks inside it. A formula moves to its row, like a fill down: `B2*C2` becomes `B3*C3`, and the copy has no stored `result`. A range that covers the copied row grows to cover the copies, as `SUM(B2:B2)` did above, and so do validations and conditional formats on that row. Excel's own Insert leaves alone a range that ends right above the inserted rows. It matches [`fillTemplate` with `insertRows`](../templates/#repeat-a-template-row).

> [!NOTE]
> A formula's stored `result` does not change when its references move. References to other workbooks and 3D references such as `Jan:Dec!A1` are not changed.

## What you get back from a loaded file

`getCellValue` and `getSheetData` return the same values you write. A loaded formula comes back as `{ formula, result? }` with the value stored in the file, a loaded error as `{ error }` and rich text as `{ richText }`. Text stays text, even when it starts with `=`.

> [!WARNING]
> A formula's `result` is the value the file stored. It does not change when you edit the cells the formula uses, so it can go stale until Excel recalculates on open. Set the cell to `{ formula }` without a `result` to drop it.

`getSheetData(name)` has holes where the file has blank rows: `length` is the last row plus one, `for...of` yields `undefined` for a hole and `JSON.stringify` writes `null`. A loaded sheet whose name Excel would reject, for example one over 31 characters, loads, but saving throws until you give it a valid name with `renameSheet`.

## What a round trip keeps

`Workbook.fromBuffer` and `fromFile` restore what the library models:

- data at its row and column, styles, merges, freeze panes and column widths
- per-side borders, row heights, hidden rows and hidden columns
- data validations, conditional formatting rules, autofilter ranges, hyperlinks and sheet visibility
- formulas with their stored results, and the seven classic error values
- outline levels, the sheet view (tab colour, right-to-left, gridlines, zoom), page setup with print area and print titles, and defined names
- pictures anchored to cells, in their own format, at the same cells and offsets, with their name and alternative text (see [Keep images in a Workbook](../images/#keep-images-in-a-workbook))
- with `workbookCharts()`, charts anchored to cells: column, bar, line, area, pie, doughnut and scatter charts are written again with `chart()`, and other charts are copied as they were (see [Keep charts in a Workbook](../charts/#keep-charts-in-a-workbook))
- theme and indexed colours, saved as the RGB colour they resolve to
- rich text, diagonal borders, notes, Excel tables with their totals row, totals formulas, calculated columns and table styles of your own, and sheet and workbook protection with the stored password hash
- with `workbookFormatExtensions()`, the Excel 2010 options of data bars and icon sets
- with `workbookThreadedComments()`, threaded comments with their replies, and with `workbookPivotTables()`, pivot tables whose source is a range of the workbook, rendered again from the source data when you save (see [Keep them in a Workbook](../pivots-comments/#keep-them-in-a-workbook))

With `workbookUnknownParts()`, they also keep the parts of the file the library does not model, and `toBuffer` and `toBlob` write them back:

- shapes, text boxes, groups and connectors, with the pictures and charts of the same sheet: a sheet's whole drawing is kept as it was when it holds anything but pictures and charts anchored to cells, or a chart and no `workbookCharts()`, and the model then writes no pictures or charts for that sheet
- pivot tables the model cannot rebuild, or every pivot table without `workbookPivotTables()`, with their caches, and slicers and timelines
- the theme, so theme fonts and the theme colours of charts, shapes and pivot styles keep their link
- macros: the VBA project, its signature, and the code names of the workbook and its sheets
- sparklines, the Excel 2010 data validations, and the Excel 2010 conditional formats the model does not hold, such as rules that point at another sheet, or every rule kept only in the Excel 2010 extension list without `workbookFormatExtensions()`
- external links, data connections, query tables, custom XML parts, custom document properties and the other parts the package or the workbook points at

A kept part is written back byte for byte unless an edit changes something it points at. Without `workbookUnknownParts()`, they are all dropped and only what the library models is saved, as `Workbook` did before 3.0.

```ts title="keep-parts.ts"
import fs from 'node:fs';
import { Workbook, workbookUnknownParts } from 'excel-bridge';

const workbook = Workbook.fromBuffer(buffer, { unknownParts: workbookUnknownParts() });
workbook.insertRows('Sales', 1);
workbook.setCellValue('Sales', 1, 0, 'b');
fs.writeFileSync(workbook.hasMacros ? 'report.xlsm' : 'report.xlsx', workbook.toBuffer());

const modelOnly = Workbook.fromBuffer(buffer);
console.log(modelOnly.hasMacros);
```

### Macros

`hasMacros` is `true` when the file was loaded with `workbookUnknownParts()` and has a VBA project. `toBuffer` then writes a macro-enabled package and `toBlob` gives it the type `application/vnd.ms-excel.sheet.macroEnabled.12`. Save it with the `.xlsm` extension: Excel does not open a macro-enabled package named `.xlsx`. The library does not read, run or change the macros, and a sheet the macros look up by name must keep that name.

### How edits change the kept parts

- Inserting or deleting rows and columns moves what the kept parts point at, by the rules for cells: the series of the charts in kept drawings and the sources of kept pivot tables, on every sheet, the anchors in kept drawings, the locations of kept pivot tables, sparklines and the ranges and formulas of the kept Excel 2010 rules. In a kept drawing, an object set in Excel to not move with cells stays where it is, and one set to move without resizing keeps its size.
- An object whose cells are all deleted, or that would be pushed past the last row or column, is removed, with its chart. A sparkline or an Excel 2010 rule whose cells are all deleted is removed.
- A kept pivot table is removed when an edit inserts or deletes rows or columns inside it, when its sheet or its source sheet is removed, or when all its source rows are deleted. A pivot cache goes with its last pivot table. Excel shows the cached values of a pivot table until it is refreshed (Data > Refresh All), unless the file asks to refresh on open.
- Slicers and timelines are kept while every pivot table and Excel table they filter is kept. When one of those is removed, or is a pivot table the model rebuilds, every slicer and timeline of the workbook is removed.
- `renameSheet` changes the sheet name in chart series, pivot sources and the Excel 2010 rules. A chart, sparkline or rule that points at a removed sheet is removed.
- The calculation chain (`xl/calcChain.xml`) is never written; Excel rebuilds it.
- A kept part whose name the writer also uses, such as `xl/drawings/drawing1.xml`, is renamed, and what points at it follows.
- The kept parts count toward `maxPartBytes` and `maxTotalBytes`. If one of them cannot be read, the round trip drops them all, as without `workbookUnknownParts()`.

## What it changes or drops

- Chart sheets, which become empty worksheets, form controls and ActiveX controls, embedded objects, a sheet's background picture, header and footer pictures, and cell metadata such as dynamic array and rich value data. Without `workbookUnknownParts()`, also the theme, macros, the pivot tables the writer cannot rebuild (their cells stay as values) and everything in a drawing but the pictures and charts anchored to cells. Use [templates](../templates/) to keep them.
- The formatting of a chart written again with `chart()` that its options do not cover, such as fonts, per-point colours, trendlines and the chart style. A chart in a drawing that is kept whole keeps its formatting.
- Filter criteria and sort state set in Excel. Rows hidden by a filter stay hidden, and `removeAutoFilter` shows the rows under the removed range.
- Links the writer does not accept (anything but `http:`, `https:`, `mailto:` or a location in the workbook), and validations of a type the reader does not know. `ExcelReader` still returns the links.
- Validation input and error messages, the error style (stop, warning, information) and the "show message" switches. Every saved rule is written to show both messages and to reject bad entries.
- Error text other than the seven classic errors, which is saved as text.
- Built-in number formats, which are written back as explicit codes, in en-US for the locale-dependent date and time formats. The built-in short date (id 14) stays the short date.
- The link between a cell's colour and the theme. A theme or indexed colour of a cell is saved as RGB, so changing the theme in Excel no longer changes it. A tinted colour can differ slightly from what Excel showed. Automatic colours, and theme colours in a file without a theme part, are dropped, and a border line without a colour becomes black.
- Split panes (dropped).
- Conditional formatting rules other than `cellIs`, `expression`, `colorScale`, `dataBar` and `iconSet`. Rules stored only in the Excel 2010 extension list that the model does not hold, such as rules that point at another sheet, are kept as they were with `workbookUnknownParts()`.
- Formatting inside a note, a note's position when it is not next to its cell, an Excel table without a header row, and a table style the file names but does not define (the table gets no style). Custom PivotTable styles are dropped.
- A pivot table's layout, filter selections, sorting and formatting when the model rebuilds it: it is saved in the compact form with every item shown. Mentions and account details in threaded comments.
- The default row height and column width.
- A shared formula, which is saved as one ordinary formula per cell.
- A defined name's formula is kept as text: renaming a sheet updates the scope of its local names but not the sheet names inside the formulas.
- A stored formula whose text starts with `=`. Excel does not write one, but a file made by 1.x from a string such as `=== Summary ===` has one. `Workbook` saves it without that first `=`, and a formula that is only `=` makes `toBuffer` throw.

A column stored with width 0 stays 0 wide when you unhide it with `setColumnHidden`. Set its width as well.

> [!LIMIT]
> `Workbook` rebuilds the sheets, the styles and the workbook part, so a kept part is written as stored: the cached values of the charts and pivot tables it keeps as they were are not updated. To change cells and leave every other byte as it is, use [templates](../templates/).
