---
title: Notes, tables and protection
description: Add cell notes, Excel tables with a totals row, sheet and workbook protection, and patch the package parts yourself with transform.
group: Guide
groupOrder: 2
order: 4.7
---

# Notes, tables and protection

`note()`, `table()`, `sheetProtection()` and `workbookProtection()` prepare a feature for the writer and carry its code with them, so a bundle that does not import them stays as small as before. Each one is read back when you pass its reader helper, as shown in [Read notes, tables and protection](#read-notes-tables-and-protection), and kept by a [`Workbook`](../workbook/) round trip.

```ts title="report.ts"
import { ExcelWriter, note, sheetProtection, table, workbookProtection } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const sales: ExcelData = {
  data: [
    ['Region', 'Units', 'Revenue'],
    ['North', 120, 15000],
    ['South', 80, 9100],
    [],
  ],
  styles: { '1-1': { locked: false }, '2-1': { locked: false } },
  notes: [note('C1', 'Revenue in EUR, before tax', { author: 'Finance' })],
  tables: [
    table('A1:C4', {
      name: 'Sales',
      style: 'TableStyleMedium9',
      totalsRow: { Region: { label: 'Total' }, Units: 'sum', Revenue: 'sum' },
    }),
  ],
  options: { name: 'Sales', protection: sheetProtection({ password: 'review' }) },
};

const bytes = new ExcelWriter({
  protection: workbookProtection({ lockStructure: true }),
}).createWorkbookBuffer([sales]);
```

## Add notes

`note(cell, text, options?)` puts a note on one cell for a sheet's `notes` list. Excel shows it when the pointer is over the cell, or all the time with `visible: true`. These are the classic notes, called comments before Excel 365; the threaded comments of Excel 365 are a different part that is not written or read.

| Option | Value | Effect |
| --- | --- | --- |
| `author` | `string` | The author Excel shows in the status bar. |
| `width`, `height` | pixels, 1 to 4000 | The box size. Default 144 × 79, Excel's own. |
| `visible` | `boolean` | Show the note without hovering. |

- **Text** is plain, with line breaks kept, and written in 9 pt Tahoma.
- **Size** is measured against Excel's default column width and row height, so the box is larger or smaller on a sheet with other widths.
- **Errors:** a range instead of one cell, a second note on the same cell, text over 32,767 characters, or a size outside 1 to 4000 throws.
- **Reading:** with `notes: readNotes()`, `sheet.notes` lists `{ cell, text, author?, width?, height?, visible? }`. Formatting inside a note from Excel, such as its bold author line, is read as plain text.

## Add Excel tables

`table(range, options)` turns a range into an Excel table for a sheet's `tables` list. The first row of the range is the header, and the column names are the header cells' text.

| Option | Value | Effect |
| --- | --- | --- |
| `name` | `string` | Required. Unique in the workbook. Letters, digits, `_` and `.`, starting with a letter or `_`, and not a cell reference such as `A1`. |
| `style` | `TableStyleLight1`–`21`, `TableStyleMedium1`–`28`, `TableStyleDark1`–`11` | Default `TableStyleMedium2`. |
| `showRowStripes` | `boolean` | Default `true`. |
| `showColumnStripes`, `showFirstColumn`, `showLastColumn` | `boolean` | Default `false`. |
| `totalsRow` | `{ [column]: function \| { label } }` | Makes the last row of the range a totals row. |

The totals functions are `sum`, `average`, `count`, `countNums`, `max`, `min`, `stdDev` and `var`. When the totals row cell is empty, the writer fills it with the matching `SUBTOTAL` formula, such as `SUBTOTAL(109,Sales[Revenue])`, or with the label. A value you put there yourself is kept.

The writer throws, instead of letting Excel repair the file, when:

- a header cell is empty, is not text, or repeats another header (ignoring case),
- the range has fewer than two rows, or three with a totals row,
- the table overlaps another table, the sheet's `autoFilter` or merged cells,
- two tables in the workbook share a name, or `totalsRow` names a column the header does not have.

With `tables: readTables()`, `sheet.tables` reads each table back as `{ range, name, style?, showRowStripes?, ..., totalsRow? }`, leaving out the defaults. A table without a header row, or with a custom style, is read without what the writer cannot write back.

> [!NOTE]
> Give a table its own filter: a table already has filter buttons, so the sheet's `autoFilter` must be somewhere else.

## Protect a sheet

`sheetProtection(options?)` goes in a sheet's `options.protection`. A protected sheet refuses edits to locked cells. Every cell is locked by default, so give the cells people may still type into `locked: false` in their [style](../styling/). `hidden: true` hides a cell's formula in the formula bar.

```ts title="protect.ts"
import { ExcelWriter, sheetProtection } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Quantity', 3],
      ['Price', 9.5],
      ['Total', { formula: 'B1*B2' }],
    ],
    styles: { '0-1': { locked: false }, '2-1': { hidden: true } },
    options: {
      protection: sheetProtection({ password: 'review', formatColumns: true, sort: true }),
    },
  },
]);
```

Each option says whether people may do something while the sheet is protected. The defaults are Excel's: selecting cells is allowed and everything else is not.

| Option | Default |
| --- | --- |
| `selectLockedCells`, `selectUnlockedCells` | `true` |
| `formatCells`, `formatColumns`, `formatRows` | `false` |
| `insertColumns`, `insertRows`, `insertHyperlinks` | `false` |
| `deleteColumns`, `deleteRows` | `false` |
| `sort`, `autoFilter`, `pivotTables` | `false` |
| `objects`, `scenarios` | `false` |

> [!WARNING]
> Sheet and workbook protection are not encryption. The file stays readable by any program, and the password is stored as a 16-bit hash that anyone can remove by editing the file. Use it to prevent accidental edits, not to keep data secret.

- **`password`** takes 1 to 255 printable ASCII characters and is stored as Excel's legacy hash: starting from 0, for each character from last to first, rotate the 15-bit value left by one bit and XOR the character code; rotate once more, XOR the length and XOR `0xCE4B`. The result is written as four hexadecimal digits, the same value openpyxl writes for the same password.
- **`passwordHash`** takes a stored hash instead: four hexadecimal digits, or the `{ algorithmName, hashValue, saltValue, spinCount }` that Excel writes. This is how a loaded file keeps its password through a `Workbook` round trip without anyone knowing it.
- **Reading:** with `protection: readProtection()`, `sheet.protection` holds `passwordHash` and the options that differ from the defaults. The plain password is never stored.
- The [streaming writer](../streaming/) takes `protection` on a sheet too.

## Protect the workbook structure

`workbookProtection(options?)` goes in the writer's `protection` option. With `lockStructure`, on by default, nobody can add, delete, rename, move or unhide sheets without the password. `lockWindows` also locks the window layout, which only some versions of Excel honour. `password` and `passwordHash` work as for a sheet, and `parseExcel(bytes, { protection: readProtection() }).protection` reads it back.

## Read notes, tables and protection

The reader leaves notes, tables and protection out unless you ask for them, so `ExcelReader` stays small. Pass `readNotes()`, `readTables()` and `readProtection()`, each in its own option, and the bundle carries only the parts you pass. `Workbook` always reads all three.

```ts title="read-notes-tables.ts"
import {
  ExcelWriter,
  note,
  parseExcel,
  readNotes,
  readProtection,
  readTables,
  sheetProtection,
  table,
} from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Item', 'Qty'],
      ['Laptop', 2],
    ],
    notes: [note('A1', 'Product name')],
    tables: [table('A1:B2', { name: 'Items' })],
    options: { name: 'Stock', protection: sheetProtection() },
  },
]);

const sheet = parseExcel(bytes, {
  notes: readNotes(),
  tables: readTables(),
  protection: readProtection(),
}).sheets[0];
console.log(sheet.notes, sheet.tables, sheet.protection);
```

Without a helper the reader does not even unzip the parts it would need: the comments and drawings for notes, and the table parts for tables.

## Change the package before it is zipped

`transform` in the writer options receives every part of the package, as a `Map` from path to text or bytes, after the writer has built them and before it zips them. Change, add or delete parts there to use a feature the library does not model. This one sets a default row height, which the writer does not write, on a sheet without column widths:

```ts title="transform.ts"
import { ExcelWriter } from 'excel-bridge';

const bytes = new ExcelWriter({
  transform: parts => {
    const sheet = parts.get('xl/worksheets/sheet1.xml');
    if (typeof sheet === 'string') {
      parts.set(
        'xl/worksheets/sheet1.xml',
        sheet.replace('<sheetData>', '<sheetFormatPr defaultRowHeight="24" customHeight="1"/><sheetData>')
      );
    }
  },
}).createWorkbookBuffer([{ data: [['Hello']] }]);
```

- A part must stay a string or a `Uint8Array`; anything else throws.
- Nothing checks what you change: keep the XML valid, and add a content type and a relationship for a new part that Excel should load.
- `Workbook.toBuffer(options)` and `toBlob(options)` pass `transform` to the writer. The streaming writer does not call it.
