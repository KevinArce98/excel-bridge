import type { CellValue } from '../core/types';
import type { ExcelData } from '../writer';
import { gridSheet, toCellValue } from './shared';
import type { GridToSheetOptions } from './shared';

export interface AgGridColumnLike {
  getColId(): string;
  getActualWidth?(): number;
}

export interface AgGridRowNodeLike {
  readonly group?: boolean;
}

export interface AgGridApiLike<Node extends AgGridRowNodeLike = AgGridRowNodeLike> {
  getAllDisplayedColumns(): readonly AgGridColumnLike[];
  getDisplayNameForColumn(column: AgGridColumnLike, location: null): string;
  forEachNodeAfterFilterAndSort(callback: (rowNode: Node, index: number) => void): void;
  getCellValue(params: {
    rowNode: Node;
    colKey: string | AgGridColumnLike;
    useFormatter?: boolean;
  }): unknown;
  getSelectedNodes(): readonly Node[];
}

export interface AgGridToSheetOptions extends GridToSheetOptions {
  formatted?: boolean;
  selectedOnly?: boolean;
}

const BUILT_IN_COLUMN = /^ag-Grid-(?:SelectionColumn|RowNumbersColumn)/;

export function agGridToSheet<Node extends AgGridRowNodeLike>(
  api: AgGridApiLike<Node>,
  {
    formatted = false,
    selectedOnly = false,
    groupRows = false,
    ...options
  }: AgGridToSheetOptions = {}
): ExcelData {
  const columns = api
    .getAllDisplayedColumns()
    .filter(column => !BUILT_IN_COLUMN.test(column.getColId()));
  const selected = selectedOnly ? new Set(api.getSelectedNodes()) : undefined;

  const data: CellValue[][] = [];
  api.forEachNodeAfterFilterAndSort(rowNode => {
    if ((rowNode.group && !groupRows) || (selected && !selected.has(rowNode))) return;
    data.push(
      columns.map(column =>
        toCellValue(
          api.getCellValue({ rowNode, colKey: column.getColId(), useFormatter: formatted })
        )
      )
    );
  });

  return gridSheet(
    columns.map(column => ({
      header: api.getDisplayNameForColumn(column, null),
      pixelWidth: column.getActualWidth?.(),
    })),
    data,
    options
  );
}
