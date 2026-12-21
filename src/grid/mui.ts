import { invalidInput } from '../core/errors';
import type { CellValue } from '../core/types';
import type { ExcelData } from '../writer';
import { gridSheet, toCellValue } from './shared';
import type { GridToSheetOptions } from './shared';

type RowId = string | number;

export interface MuiDataGridColumnLike {
  readonly field: string;
  readonly headerName?: string;
  readonly type?: string;
  readonly computedWidth?: number;
  readonly disableExport?: boolean;
}

export interface MuiDataGridApiLike {
  readonly state: {
    readonly filter: { readonly filteredRowsLookup: Readonly<Record<string, boolean>> };
  };
  getVisibleColumns(): readonly MuiDataGridColumnLike[];
  getSortedRowIds(): readonly RowId[];
  getRowNode(id: RowId): { readonly type: string } | null;
  getRow(id: RowId): unknown;
  getRowValue(row: unknown, column: MuiDataGridColumnLike): unknown;
  getRowFormattedValue(row: unknown, column: MuiDataGridColumnLike): unknown;
  getSelectedRows(): ReadonlyMap<RowId, unknown>;
}

export interface MuiDataGridApiRefLike {
  readonly current: MuiDataGridApiLike | null;
}

export interface MuiDataGridToSheetOptions extends GridToSheetOptions {
  formatted?: boolean;
  selectedOnly?: boolean;
}

const CHECKBOX_FIELD = '__check__';

const isExported = ({ field, type, disableExport }: MuiDataGridColumnLike): boolean =>
  disableExport !== true && field !== CHECKBOX_FIELD && type !== 'actions';

export function muiDataGridToSheet(
  apiRef: MuiDataGridApiRefLike,
  {
    formatted = false,
    selectedOnly = false,
    groupRows = false,
    ...options
  }: MuiDataGridToSheetOptions = {}
): ExcelData {
  const api = apiRef.current;
  if (!api) throw invalidInput('apiRef.current is null: export once the DataGrid has rendered');

  const columns = api.getVisibleColumns().filter(isExported);
  const filteredRows = api.state.filter.filteredRowsLookup;
  const selected = selectedOnly ? api.getSelectedRows() : undefined;

  const data: CellValue[][] = [];
  for (const id of api.getSortedRowIds()) {
    if (filteredRows[id] === false || (selected && !selected.has(id))) continue;
    const type = api.getRowNode(id)?.type;
    if (type !== 'leaf' && !(groupRows && type === 'group')) continue;
    const row = api.getRow(id);
    data.push(
      columns.map(column =>
        toCellValue(
          formatted ? api.getRowFormattedValue(row, column) : api.getRowValue(row, column)
        )
      )
    );
  }

  return gridSheet(
    columns.map(column => ({
      header: column.headerName ?? column.field,
      pixelWidth: column.computedWidth,
    })),
    data,
    options
  );
}
