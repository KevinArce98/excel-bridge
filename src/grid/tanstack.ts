import { invalidInput } from '../core/errors';
import type { CellValue } from '../core/types';
import type { ExcelData } from '../writer';
import { gridSheet, toCellValue } from './shared';
import type { GridToSheetOptions } from './shared';

export interface TanStackColumnLike {
  readonly id: string;
  readonly accessorFn?: unknown;
  readonly columnDef: {
    readonly header?: unknown;
    readonly accessorKey?: unknown;
    readonly meta?: unknown;
  };
  getSize?(): number;
}

export interface TanStackRowLike {
  readonly id: string;
  getValue(columnId: string): unknown;
  getLeafRows(): readonly TanStackRowLike[];
  getIsGrouped?(): boolean;
  getIsSelected?(): boolean;
}

export interface TanStackRowModelLike {
  readonly rows: readonly TanStackRowLike[];
}

export interface TanStackTableLike {
  getAllLeafColumns(): readonly TanStackColumnLike[];
  getVisibleLeafColumns?(): readonly TanStackColumnLike[];
  getCenterVisibleLeafColumns?(): readonly TanStackColumnLike[];
  getLeftVisibleLeafColumns?(): readonly TanStackColumnLike[];
  getRightVisibleLeafColumns?(): readonly TanStackColumnLike[];
  getStartVisibleLeafColumns?(): readonly TanStackColumnLike[];
  getEndVisibleLeafColumns?(): readonly TanStackColumnLike[];
  getRowModel(): TanStackRowModelLike;
  getPrePaginationRowModel?(): TanStackRowModelLike;
  getPrePaginatedRowModel?(): TanStackRowModelLike;
}

export interface TanStackTableToSheetOptions extends GridToSheetOptions {
  rows?: 'all' | 'page' | 'selected';
}

const ROW_SOURCES: readonly string[] = ['all', 'page', 'selected'];

const headerOf = ({ id, columnDef: { header, accessorKey, meta } }: TanStackColumnLike): string => {
  const excelHeader = (meta as { excelHeader?: unknown } | null | undefined)?.excelHeader;
  if (typeof excelHeader === 'string') return excelHeader;
  if (typeof header === 'string') return header;
  return typeof accessorKey === 'string' ? accessorKey : id;
};

const displayedColumnsOf = (table: TanStackTableLike): readonly TanStackColumnLike[] => {
  const center = table.getCenterVisibleLeafColumns?.();
  if (!center) return table.getVisibleLeafColumns?.() ?? table.getAllLeafColumns();
  return [
    ...(table.getLeftVisibleLeafColumns?.() ?? table.getStartVisibleLeafColumns?.() ?? []),
    ...center,
    ...(table.getRightVisibleLeafColumns?.() ?? table.getEndVisibleLeafColumns?.() ?? []),
  ];
};

const rowModelOf = (
  table: TanStackTableLike,
  rows: TanStackTableToSheetOptions['rows']
): TanStackRowModelLike =>
  rows === 'page'
    ? table.getRowModel()
    : (table.getPrePaginationRowModel?.() ??
      table.getPrePaginatedRowModel?.() ??
      table.getRowModel());

export function tanStackTableToSheet(
  table: TanStackTableLike,
  { rows = 'all', groupRows = false, ...options }: TanStackTableToSheetOptions = {}
): ExcelData {
  if (!ROW_SOURCES.includes(rows)) {
    throw invalidInput(`rows must be 'all', 'page' or 'selected', not ${String(rows)}`);
  }
  const columns = displayedColumnsOf(table).filter(column => column.accessorFn !== undefined);

  const seen = new Set<string>();
  const data: CellValue[][] = [];
  const add = (row: TanStackRowLike): void => {
    if (seen.has(row.id)) return;
    seen.add(row.id);
    if (!groupRows && row.getIsGrouped?.()) return;
    if (rows === 'selected' && !row.getIsSelected?.()) return;
    data.push(columns.map(column => toCellValue(row.getValue(column.id))));
  };
  for (const row of rowModelOf(table, rows).rows) {
    add(row);
    row.getLeafRows().forEach(add);
  }

  return gridSheet(
    columns.map(column => ({ header: headerOf(column), pixelWidth: column.getSize?.() })),
    data,
    options
  );
}
