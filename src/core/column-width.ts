import { invalidInput } from './errors';
import { rowIndexes } from './rows';
import { splitCell } from './cells';
import { CellValue } from './types';

const displayedText = (cell: CellValue): string => {
  const { formula, value } = splitCell(cell);
  const shown = value ?? (formula === undefined ? undefined : `=${formula}`);
  return (typeof shown === 'object' && 'error' in shown ? shown.error : shown)?.toString() || '';
};

export function calculateColumnWidths(data: CellValue[][]): number[] {
  const widths: number[] = [];
  let maxCols = 0;

  rowIndexes(data).forEach(index => {
    const row = data[index];
    maxCols = Math.max(maxCols, row.length);
    row.forEach((cell, colIndex) => {
      const cellText = displayedText(cell);
      widths[colIndex] = Math.max(widths[colIndex] ?? 0, estimateTextWidth(cellText));
    });
  });

  return Array.from({ length: maxCols }, (_, colIndex) =>
    Math.min(Math.max(widths[colIndex] ?? 0, 8), 50)
  );
}

function estimateTextWidth(text: string): number {
  if (!text) return 8;

  let width = text.length * 1.2;

  const wideChars = text.match(/[WMm@]/g);
  if (wideChars) {
    width += wideChars.length * 0.5;
  }

  width += 2;

  return Math.ceil(width);
}

const DEFAULT_COLUMN_WIDTH = 9.140625;
const MAX_COLUMN_WIDTH = 255;

const checkColumnWidth = (width: unknown, index: number): number => {
  if (
    typeof width !== 'number' ||
    !Number.isFinite(width) ||
    width < 0 ||
    width > MAX_COLUMN_WIDTH
  ) {
    throw invalidInput(
      `Column ${index + 1} width ${String(width)} must be from 0 to ${MAX_COLUMN_WIDTH}`
    );
  }
  return width;
};

export function generateColsXml(
  widths: Array<number | null | undefined>,
  { hiddenColumns = [] }: { hiddenColumns?: Iterable<number> } = {}
): string {
  const hidden = new Set(hiddenColumns);
  const columns: number[] = [];
  widths.forEach((width, index) => {
    if (width !== undefined && width !== null) columns[index] = checkColumnWidth(width, index);
  });
  hidden.forEach(index => {
    columns[index] ??= DEFAULT_COLUMN_WIDTH;
  });

  const lines: string[] = [];
  let runStart = -1;
  columns.forEach((width, index) => {
    if (runStart < 0) runStart = index;
    const next = index + 1;
    const continues =
      next in columns && columns[next] === width && hidden.has(next) === hidden.has(index);
    if (continues) return;
    const hiddenAttr = hidden.has(index) ? ' hidden="1"' : '';
    lines.push(
      `    <col min="${runStart + 1}" max="${index + 1}" width="${width}" customWidth="1"${hiddenAttr}/>`
    );
    runStart = -1;
  });

  if (lines.length === 0) return '';
  return `  <cols>\n${lines.join('\n')}\n  </cols>`;
}
