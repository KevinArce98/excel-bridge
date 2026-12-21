---
title: Edit a workbook
description: Build a workbook with Workbook, or load one, change cells, styles and layout, and save it back.
group: Guide
groupOrder: 2
order: 7
---

# Edit a workbook

`Workbook` builds a workbook, or loads one, edits it and saves it back, without rebuilding sheet data by hand. It rebuilds the file from what the library models, so it suits files this library wrote and simple files from other tools.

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

Load with `Workbook.fromBuffer(buffer)`, or `await Workbook.fromFile(file)` in the browser. Both take the same [reader limits](../errors/) as `ExcelReader`. Save with `toBuffer()` or `toBlob()`.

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
| Notes and tables | `setNote`, `getNotes`, `removeNote`, `addTable`, `getTables`, `removeTable` |
| Protection | `setSheetProtection`/`getSheetProtection`, `setWorkbookProtection`/`getWorkbookProtection` (pass `null` to remove it) |
| Document | `getMetadata`, `setMetadata`, `setDefinedName`, `getDefinedNames`, `removeDefinedName` |
| Output | `toBuffer`, `toBlob` |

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
- Images and notes move with their cells. An image that spans the inserted rows grows; one whose cells are all deleted is removed, and a note on a deleted cell is removed.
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

`Workbook.fromBuffer` and `fromFile` restore:

- data at its row and column, styles, merges, freeze panes and column widths
- per-side borders, row heights, hidden rows and hidden columns
- data validations, conditional formatting rules, autofilter ranges, hyperlinks and sheet visibility
- formulas with their stored results, and the seven classic error values
- outline levels, the sheet view (tab colour, right-to-left, gridlines, zoom), page setup with print area and print titles, and defined names
- pictures anchored to cells, in their own format, at the same cells and offsets, with their name and alternative text (see [Keep images in a Workbook](../images/#keep-images-in-a-workbook))
- theme and indexed colours, saved as the RGB colour they resolve to
- rich text, diagonal borders, notes, Excel tables with their totals row, and sheet and workbook protection with the stored password hash

## What it changes or drops

- Charts, threaded comments, pivot tables, themes and macros, and the pictures the reader skips: shapes, pictures inside a group, pictures anchored to a fixed position and linked pictures. Use [templates](../templates/) to keep them.
- Filter criteria and sort state set in Excel. Rows hidden by a filter stay hidden, and `removeAutoFilter` shows the rows under the removed range.
- Links the writer does not accept (anything but `http:`, `https:`, `mailto:` or a location in the workbook), and validations of a type the reader does not know. `ExcelReader` still returns the links.
- Validation input and error messages, the error style (stop, warning, information) and the "show message" switches. Every saved rule is written to show both messages and to reject bad entries.
- Error text other than the seven classic errors, which is saved as text.
- Built-in number formats, which are written back as explicit codes, in en-US for the locale-dependent date and time formats. The built-in short date (id 14) stays the short date.
- The link between a colour and the theme. A theme or indexed colour is saved as RGB, so changing the theme in Excel no longer changes it. A tinted colour can differ slightly from what Excel showed. Automatic colours, and theme colours in a file without a theme part, are dropped, and a border line without a colour becomes black.
- Split panes (dropped).
- Conditional formatting rules other than `cellIs`, `expression`, `colorScale`, `dataBar` and `iconSet`, and the Excel 2010 extensions of data bars and icon sets.
- Formatting inside a note, a note's position when it is not next to its cell, an Excel table without a header row, and a table's custom style (it gets `TableStyleMedium2`).
- The default row height and column width.
- A shared formula, which is saved as one ordinary formula per cell.
- A defined name's formula is kept as text: renaming a sheet updates the scope of its local names but not the sheet names inside the formulas.
- A stored formula whose text starts with `=`. Excel does not write one, but a file made by 1.x from a string such as `=== Summary ===` has one. `Workbook` saves it without that first `=`, and a formula that is only `=` makes `toBuffer` throw.

A column stored with width 0 stays 0 wide when you unhide it with `setColumnHidden`. Set its width as well.

> [!LIMIT]
> If you need to edit a file and keep everything you did not touch, such as a template with charts or macros, `Workbook` is the wrong tool: it rebuilds the file from its model. hucre's `openXlsx` and `saveXlsx` keep the parts they do not model.
