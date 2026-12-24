import { indexToCoordinate } from '../core/cell-ref';
import { isDate } from '../core/date-utils';
import type { CellStyle, CellValue } from '../core/types';
import type { ExcelData, SheetOptions } from '../writer';

export interface GridToSheetOptions {
  name?: string;
  headerStyle?: boolean | CellStyle;
  groupRows?: boolean;
  freezeHeader?: boolean;
  autoFilter?: boolean;
  autoWidth?: boolean;
}

export interface GridColumn {
  header: string;
  pixelWidth?: number;
}

const PIXELS_PER_WIDTH_UNIT = 7;
const MAX_COLUMN_WIDTH = 255;
const BOLD: CellStyle = { bold: true };

const widthFromPixels = (pixels: number | undefined): number | undefined =>
  typeof pixels === 'number' && pixels > 0
    ? Math.min(MAX_COLUMN_WIDTH, Math.round((pixels / PIXELS_PER_WIDTH_UNIT) * 100) / 100)
    : undefined;

export const toCellValue = (value: unknown): CellValue => {
  if (value === null || value === undefined || value === '') return null;
  if (typeof value === 'string' || typeof value === 'boolean') return value;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  if (value instanceof Date) return isDate(value) ? value : null;
  if (Array.isArray(value)) return value.join(', ');
  return String(value);
};

const columnWidthsOf = (columns: GridColumn[]): number[] | undefined => {
  const widths: number[] = [];
  columns.forEach(({ pixelWidth }, index) => {
    const width = widthFromPixels(pixelWidth);
    if (width !== undefined) widths[index] = width;
  });
  return widths.length > 0 ? widths : undefined;
};

export function gridSheet(
  columns: GridColumn[],
  rows: CellValue[][],
  {
    name,
    headerStyle = true,
    freezeHeader = true,
    autoFilter = true,
    autoWidth = false,
  }: GridToSheetOptions
): ExcelData {
  const data = [columns.map(column => column.header) as CellValue[]].concat(rows);

  const style = headerStyle === true ? BOLD : headerStyle || undefined;
  const styles: Record<string, CellStyle> = {};
  if (style) columns.forEach((_, col) => (styles[`0-${col}`] = style));

  const options: SheetOptions = {};
  if (name !== undefined) options.name = name;
  if (freezeHeader) options.freezePane = { row: 1 };
  if (autoFilter && columns.length > 0) {
    options.autoFilter = { range: `A1:${indexToCoordinate(data.length - 1, columns.length - 1)}` };
  }
  const columnWidths = columnWidthsOf(columns);
  if (autoWidth) options.autoWidth = true;
  else if (columnWidths) options.columnWidths = columnWidths;

  return {
    data,
    ...(Object.keys(styles).length > 0 ? { styles } : {}),
    options,
  };
}
