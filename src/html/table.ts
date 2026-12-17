import { indexToCoordinate } from '../core/cell-ref';
import type { CellStyle, CellValue } from '../core/types';
import type { ExcelData } from '../writer';

export interface HtmlTableCellLike {
  readonly rowSpan: number;
  readonly colSpan: number;
  readonly textContent: string | null;
  readonly tagName: string;
}

export interface HtmlTableRowLike {
  readonly cells: ArrayLike<HtmlTableCellLike>;
}

export interface HtmlTableLike {
  readonly rows: ArrayLike<HtmlTableRowLike>;
}

export interface TableToSheetOptions {
  name?: string;
  raw?: boolean;
  headerStyle?: boolean | CellStyle;
  skipHidden?: boolean;
}

const MAX_COLSPAN = 1000;

const NUMBER_TEXT = /^-?(?:0|[1-9]\d{0,2}(?:,\d{3})+|[1-9]\d*)(?:\.\d+)?$/;

const cellValue = (cell: HtmlTableCellLike, raw: boolean): CellValue => {
  const text = (cell.textContent ?? '').replace(/\s+/g, ' ').trim();
  if (text === '') return null;
  if (raw || !NUMBER_TEXT.test(text)) return text;
  const number = Number(text.replace(/,/g, ''));
  return Number.isSafeInteger(Math.trunc(number)) ? number : text;
};

const isHidden = (row: HtmlTableRowLike): boolean =>
  typeof getComputedStyle === 'function' &&
  getComputedStyle(row as unknown as Element).display === 'none';

const spanOf = (span: number, fallback: number): number =>
  span === 0 ? fallback : Math.max(1, Math.min(Math.floor(span) || 1, fallback));

export function tableToSheet(
  table: HtmlTableLike,
  { name, raw = false, headerStyle, skipHidden = false }: TableToSheetOptions = {}
): ExcelData {
  const sourceRows = Array.from(table.rows);
  const outputRow: number[] = [];
  let visibleCount = 0;
  sourceRows.forEach((row, index) => {
    outputRow[index] = skipHidden && isHidden(row) ? -1 : visibleCount++;
  });

  const thStyle = headerStyle === true ? { bold: true } : headerStyle || undefined;
  const data: CellValue[][] = Array.from({ length: visibleCount }, () => []);
  const styles: Record<string, CellStyle> = {};
  const mergeCells: string[] = [];
  const taken = new Set<string>();

  sourceRows.forEach((row, rowIndex) => {
    if (outputRow[rowIndex] < 0) return;
    let column = 0;
    for (const cell of Array.from(row.cells)) {
      while (taken.has(`${rowIndex}-${column}`)) column++;
      const rowSpan = spanOf(cell.rowSpan, sourceRows.length - rowIndex);
      const colSpan = spanOf(cell.colSpan || 1, MAX_COLSPAN);
      for (let down = 0; down < rowSpan; down++) {
        for (let across = 0; across < colSpan; across++) {
          taken.add(`${rowIndex + down}-${column + across}`);
        }
      }

      const top = outputRow[rowIndex];
      if (top >= 0) {
        data[top][column] = cellValue(cell, raw);
        if (thStyle && cell.tagName.toUpperCase() === 'TH') styles[`${top}-${column}`] = thStyle;
        let bottom = top;
        for (let down = 1; down < rowSpan; down++) {
          bottom = Math.max(bottom, outputRow[rowIndex + down]);
        }
        if (bottom > top || colSpan > 1) {
          mergeCells.push(
            `${indexToCoordinate(top, column)}:${indexToCoordinate(bottom, column + colSpan - 1)}`
          );
        }
      }
      column += colSpan;
    }
  });

  return {
    data: data.map(cells => Array.from(cells, value => value ?? null)),
    ...(mergeCells.length > 0 ? { mergeCells } : {}),
    ...(Object.keys(styles).length > 0 ? { styles } : {}),
    ...(name === undefined ? {} : { options: { name } }),
  };
}
