# Foreign-file fixtures

Workbooks written by other libraries, kept so the reader and `Workbook` are tested on files this
package did not produce.

| File                        | Written by                                       | What it holds                                                                                                                                                                                                                                                                                                                                                                          |
| --------------------------- | ------------------------------------------------ | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `exceljs-report.xlsx`       | ExcelJS 4.4.0                                    | Header fill and bold, whole-number validation, freeze pane, cached formula value, merged range, hidden second sheet.                                                                                                                                                                                                                                                                   |
| `exceljs-text.xlsx`         | ExcelJS 4.4.0                                    | Shared strings with rich text runs, `xml:space="preserve"`, entities, emoji, CJK, Arabic, a leading-zero string and a 300-character string.                                                                                                                                                                                                                                            |
| `sheetjs-report.xlsx`       | SheetJS `xlsx` 0.18.5                            | The date is an ISO `t="d"` cell. No styles or freeze pane.                                                                                                                                                                                                                                                                                                                             |
| `sheetjs-text.xlsx`         | SheetJS `xlsx` 0.18.5                            | Seven text cells written as `t="str"`, one with a formula; the padded, tabbed and multi-line ones carry `<v xml:space="preserve">`. Not yet produced by `scripts/generate-fixtures.mjs`.                                                                                                                                                                                               |
| `hucre-report.xlsx`         | hucre 1.2.0                                      | Header fill and bold, freeze pane, formula without a cached value.                                                                                                                                                                                                                                                                                                                     |
| `sheetjs-values.xls`        | SheetJS 0.20.3 (`@e965/xlsx`), `bookType: 'xls'` | BIFF8 in a version 3 compound file. Numbers, booleans, the seven classic errors, 1900 dates with built-in and custom formats, custom number formats, a formula with a cached number, Unicode and multi-line text, a merged range, column widths and a hidden column, 401 shared strings over several CONTINUE records (one of 4,003 characters), and a hidden and a very hidden sheet. |
| `sheetjs-values.xlsx`       | SheetJS 0.20.3                                   | The same workbook object as `sheetjs-values.xls`, written as `.xlsx`, to compare `parseXls` with `parseExcel`.                                                                                                                                                                                                                                                                         |
| `sheetjs-1904.xls`          | SheetJS 0.20.3, `bookType: 'xls'`                | A 1904 date system workbook small enough for its workbook stream to sit in the mini stream.                                                                                                                                                                                                                                                                                            |
| `sheetjs-1904.xlsx`         | SheetJS 0.20.3                                   | The same workbook as `sheetjs-1904.xls`, written as `.xlsx`.                                                                                                                                                                                                                                                                                                                           |
| `sheetjs-xls-readings.json` | SheetJS 0.20.3                                   | What `XLSX.read` returns for each `.xls` above: sheet names, visibility, the date system and every cell as `[address, type, value]` (the error text for errors). The tests compare `parseXls` with it.                                                                                                                                                                                 |
| `exceljs-template.xlsx`     | ExcelJS 4.4.0         | An invoice template for `fillTemplate` with `insertRows`: placeholders in shared strings, an Excel table over the template row, a merged range in it, whole-number and list validation, an expression conditional format, a total formula and a note below it, two images (one above the table, one below), internal and external hyperlinks, a defined name, a print area and a second sheet with formulas that point at the template row. |
| `hucre-chart-template.xlsx` | hucre 1.2.0           | A template row `{{sales}}` with a total below it and two charts whose series read the template row: a column chart anchored below the data and a line chart anchored beside it.                                                                                                                                                                                                                                                             |
| `hucre-unmodeled.xlsx`     | hucre 1.2.0           | Parts `Workbook` does not model, for the round-trip tests: a `Data` sheet with three sparklines, a column chart over `B2:B4`, a text box and a picture in one drawing, and a `Pivot` sheet with a pivot table (cache, records and table) over `Data!A1:D4`, plus the theme. |

SheetJS 0.20.3 writes numbers as NUMBER records, never RK or MULRK, writes FORMULA records only for
formulas given as BIFF tokens, cannot store a cached string, boolean or error result, writes no ROW,
PANE or STRING records, and splits shared strings only between strings. It hangs when one shared
string is longer than 8,224 bytes, so the generator keeps every string below that. The tests in
`xls-reader.test.ts` build BIFF8 records and compound files by hand for those cases.

The three `*-report` files hold the same small report: a header row, a data row, a total row and a
footnote row with a merged range, separated by blank rows, plus a hidden second sheet.

Things to know before relying on them:

- Microsoft Excel 16.118 for Mac asks to repair `exceljs-template.xlsx`: ExcelJS 4.4.0 writes `<legacyDrawing>` after `<tableParts>`, against the order the schema sets. `fillTemplate` keeps that order, so its output from this file needs the same repair. With the two elements swapped, the template and its filled copy opened in Excel without a repair prompt (checked by hand on 2026-12-21).

- ExcelJS stamps `<Application>Microsoft Excel</Application>` in `docProps/app.xml`. These files were
  not saved by Excel.
- Regenerate with `node scripts/generate-fixtures.mjs`. It installs the pinned versions in a
  temporary directory and runs with `TZ=UTC`, so the logical content is stable. The bytes are not:
  zip timestamps and some library timestamps change on every run. The `.xls` files came out the
  same byte for byte on two runs.
- The generator only writes files, so the known advisories in `xlsx` 0.18.5 do not apply to it.
- The files contain invented data and no personal data. They include boilerplate generated by the
  libraries above.

Files saved by Excel, LibreOffice and Google Sheets are still missing, `.xls` included: one attempt to
save an `.xls` with Microsoft Excel 16.118 for Mac through AppleScript timed out after 60 seconds. Add
them here when they are available, with a row in the table above.
