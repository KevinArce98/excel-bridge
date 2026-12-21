import { parseRange } from '../core/cell-ref';
import { pivotTable, renderPivotTables } from '../pivot-tables';
import { readPivotTables } from '../reader/pivot-tables';
import type { ParsedPivotTable } from '../reader/pivot-tables';
import { acceptOrDrop } from './model';
import type { WorkbookSheet } from './model';
import type { WorkbookPivotTablesPart } from './parts';

const withoutArea = (sheet: WorkbookSheet, range: string): WorkbookSheet => {
  const { start, end } = parseRange(range);
  const data = sheet.data.slice();
  const styles = { ...sheet.styles };
  for (let row = start.row; row <= end.row; row++) {
    const cells = data[row]?.slice();
    for (let col = start.col; col <= end.col; col++) {
      if (cells) delete cells[col];
      delete styles[`${row}-${col}`];
    }
    if (cells?.some(cell => cell !== undefined)) data[row] = cells;
    else delete data[row];
  }
  return { ...sheet, data, styles };
};

const keepPivotTables = (sheets: WorkbookSheet[], parsed: ParsedPivotTable[][]): void => {
  const names = sheets.map(sheet => sheet.name);
  parsed.forEach((pivots, index) => {
    for (const { range, ...entry } of pivots) {
      const [kept] = acceptOrDrop(sheets[index], host => {
        const cleared = withoutArea(host, range);
        const pivotTables = [...host.pivotTables, pivotTable(entry).pivotTable];
        renderPivotTables(
          pivotTables,
          {
            ...cleared,
            tables: cleared.tables.map(each => ({ table: each })),
            options: { autoFilter: cleared.autoFilter },
          },
          { names, sheets: sheets.map(sheet => (sheet === host ? cleared : sheet)) }
        );
        return { ...cleared, pivotTables };
      });
      if (kept) sheets[index] = kept;
    }
  });
};

export const workbookPivotTables = (): WorkbookPivotTablesPart => ({
  kind: 'workbookPivotTables',
  reader: readPivotTables(),
  load: keepPivotTables,
  pivotTable,
});
