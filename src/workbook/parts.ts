import type { SheetChart, SheetPivotTable, SheetThreadedComment } from '../core/drawings';
import type { ReaderLimitOptions } from '../core/reader-limits';
import type { GridShift } from '../core/shift';
import type { ConditionalFormat, PivotTableOptions, ThreadedCommentOptions } from '../core/types';
import type { ReadChartsPart, SourcedChart } from '../reader/charts';
import type { ColorResolver } from '../reader/colors';
import type { ReadFormatExtensionsPart } from '../reader/format-extensions';
import type { ParsedPivotTable, ReadPivotTablesPart } from '../reader/pivot-tables';
import type { ReadThreadedCommentsPart } from '../reader/threaded-comments';
import type { XmlTree } from '../reader/xml';
import type { CarriedPackage } from './carry';
import type { WorkbookSheet } from './model';

export type ModeledRules = (block: XmlTree | undefined, color: ColorResolver) => boolean[];

export interface CarryModel {
  charts: boolean;
  rules?: ModeledRules;
}

export interface WorkbookChartsPart {
  readonly kind: 'workbookCharts';
  readonly reader: ReadChartsPart;
  readonly restore: (chart: SourcedChart) => SheetChart[];
  readonly shift: (chart: SourcedChart, move: (formula: string) => string) => SourcedChart;
}

export interface WorkbookPivotTablesPart {
  readonly kind: 'workbookPivotTables';
  readonly reader: ReadPivotTablesPart;
  readonly load: (sheets: WorkbookSheet[], parsed: ParsedPivotTable[][]) => void;
  readonly pivotTable: (options: PivotTableOptions) => SheetPivotTable;
}

export interface WorkbookThreadedCommentsPart {
  readonly kind: 'workbookThreadedComments';
  readonly reader: ReadThreadedCommentsPart;
  readonly threadedComment: (cell: string, options: ThreadedCommentOptions) => SheetThreadedComment;
}

export interface WorkbookFormatExtensionsPart {
  readonly kind: 'workbookFormatExtensions';
  readonly reader: ReadFormatExtensionsPart;
  readonly writable: (format: ConditionalFormat) => ConditionalFormat;
  readonly modeledRules: ModeledRules;
}

export interface WorkbookUnknownPartsPart {
  readonly kind: 'workbookUnknownParts';
  readonly load: (
    bytes: Uint8Array,
    options: ReaderLimitOptions,
    model: CarryModel,
    sheets: WorkbookSheet[]
  ) => CarriedPackage | undefined;
  readonly shift: (
    pkg: CarriedPackage,
    sheets: WorkbookSheet[],
    edited: WorkbookSheet,
    shift: GridShift
  ) => void;
  readonly rename: (pkg: CarriedPackage, sheets: WorkbookSheet[], from: string, to: string) => void;
  readonly apply: (
    pkg: CarriedPackage,
    sheets: WorkbookSheet[],
    parts: Map<string, string | Uint8Array>
  ) => void;
  readonly keepsDrawing: (sheet: WorkbookSheet) => boolean;
  readonly hasMacros: (pkg: CarriedPackage) => boolean;
}

export interface WorkbookParts {
  charts?: WorkbookChartsPart;
  pivotTables?: WorkbookPivotTablesPart;
  threadedComments?: WorkbookThreadedCommentsPart;
  formatExtensions?: WorkbookFormatExtensionsPart;
  unknownParts?: WorkbookUnknownPartsPart;
}
