import type {
  AutoFilter,
  CellStyle,
  CellValidation,
  CellValue,
  ConditionalFormat,
  Hyperlink,
  Note,
  PageSetup,
  SheetProtection,
  SheetState,
  SheetView,
  TableDefinition,
} from '../core/types';
import type { ParsedImage } from '../reader/images';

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
  protection?: SheetProtection;
}
