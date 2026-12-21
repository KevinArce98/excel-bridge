import type {
  AutoFilter,
  CellStyle,
  CellValidation,
  CellValue,
  ConditionalFormat,
  Hyperlink,
  Note,
  PageSetup,
  PivotTableDefinition,
  SheetProtection,
  SheetState,
  SheetView,
  TableDefinition,
  ThreadedComment,
} from '../core/types';
import type { ParsedImage } from '../reader/images';
import type { SourcedChart } from '../reader/charts';
import type { CarriedSheet } from './carry';

export interface WorkbookSheet {
  name: string;
  state?: SheetState;
  data: CellValue[][];
  styles: Record<string, CellStyle>;
  validations: CellValidation[];
  mergeCells: string[];
  conditionalFormats: ConditionalFormat[];
  hyperlinks: Hyperlink[];
  images: ParsedImage[];
  charts: SourcedChart[];
  autoFilter?: AutoFilter;
  freezePane?: { row?: number; col?: number };
  columnWidths?: number[];
  rowHeights?: Record<number, number>;
  hiddenRows: Set<number>;
  hiddenColumns: Set<number>;
  rowOutlineLevels?: Record<number, number>;
  columnOutlineLevels?: Record<number, number>;
  view?: SheetView;
  pageSetup?: PageSetup;
  autoWidth?: boolean;
  notes: Note[];
  tables: TableDefinition[];
  pivotTables: PivotTableDefinition[];
  threadedComments: ThreadedComment[];
  protection?: SheetProtection;
  carried?: CarriedSheet;
}

export const acceptOrDrop = <T>(value: T, canonicalize: (value: T) => T): T[] => {
  try {
    return [canonicalize(value)];
  } catch {
    return [];
  }
};
