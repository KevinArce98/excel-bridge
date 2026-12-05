import { invalidInput } from './errors';
import { EXCEL_LIMITS } from './date-utils';
import { MAX_ROW_HEIGHT, isRowHeight } from './row-height';
import { rowIndexes } from './rows';
import type { SheetLayout } from './types';
import { checkOutlineLevel } from './sheet-setup';

export interface PreparedLayout {
  rows: number[];
  hiddenColumns: Set<number>;
  columnOutlineLevels: Map<number, number>;
  rowAttributes: (rowIndex: number) => string;
}

const checkIndex = (kind: string, index: number, limit: number): void => {
  if (!Number.isInteger(index) || index < 0 || index >= limit) {
    throw invalidInput(`${kind} index ${index} must be a whole number from 0 to ${limit - 1}`);
  }
};

export const prepareLayout = ({
  rowHeights = {},
  hiddenRows = [],
  hiddenColumns = [],
  rowOutlineLevels = {},
  columnOutlineLevels = {},
}: SheetLayout): PreparedLayout => {
  const heightRows = rowIndexes(rowHeights);
  const outlineRows = rowIndexes(rowOutlineLevels).filter(row => rowOutlineLevels[row]);
  outlineRows.forEach(row => {
    checkIndex('Row', row, EXCEL_LIMITS.MAX_ROWS);
    checkOutlineLevel(`Row ${row + 1}`, rowOutlineLevels[row]);
  });
  const columnLevels = new Map<number, number>();
  rowIndexes(columnOutlineLevels).forEach(column => {
    checkIndex('Column', column, EXCEL_LIMITS.MAX_COLS);
    const level = checkOutlineLevel(`Column ${column + 1}`, columnOutlineLevels[column]);
    if (level) columnLevels.set(column, level);
  });
  const hiddenRowSet = new Set(hiddenRows);
  const hiddenColumnSet = new Set(hiddenColumns);

  heightRows.forEach(row => {
    checkIndex('Row', row, EXCEL_LIMITS.MAX_ROWS);
    if (!isRowHeight(rowHeights[row])) {
      throw invalidInput(
        `Row ${row + 1} height ${rowHeights[row]} must be above 0 and at most ${MAX_ROW_HEIGHT} points`
      );
    }
  });
  hiddenRowSet.forEach(row => checkIndex('Row', row, EXCEL_LIMITS.MAX_ROWS));
  hiddenColumnSet.forEach(column => checkIndex('Column', column, EXCEL_LIMITS.MAX_COLS));

  return {
    rows: [...new Set([...heightRows, ...hiddenRowSet, ...outlineRows])].sort((a, b) => a - b),
    hiddenColumns: hiddenColumnSet,
    columnOutlineLevels: columnLevels,
    rowAttributes: row =>
      (rowHeights[row] ? ` ht="${rowHeights[row]}" customHeight="1"` : '') +
      (hiddenRowSet.has(row) ? ' hidden="1"' : '') +
      (rowOutlineLevels[row] ? ` outlineLevel="${rowOutlineLevels[row]}"` : ''),
  };
};
