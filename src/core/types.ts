import type { EXCEL_ERRORS } from './cells';
import type { CellBorder } from './borders';

export type {
  CellBorder,
  BorderSide,
  BorderSides,
  BorderLine,
  BorderLines,
  BorderSideName,
  BorderStyleName,
  ParsedBorder,
} from './borders';

export type ExcelErrorValue = (typeof EXCEL_ERRORS)[number];

export interface ErrorCell {
  error: ExcelErrorValue;
  formula?: never;
  text?: never;
  richText?: never;
}

export interface TextCell {
  text: string;
  formula?: never;
  error?: never;
  richText?: never;
}

export interface RichTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
}

export interface RichTextCell {
  richText: RichTextRun[];
  formula?: never;
  text?: never;
  error?: never;
}

export type FormulaResult = string | number | boolean | Date | ErrorCell;

export interface FormulaCell {
  formula: string;
  result?: FormulaResult;
  text?: never;
  error?: never;
  richText?: never;
}

export type CellValue =
  | string
  | number
  | boolean
  | Date
  | null
  | undefined
  | FormulaCell
  | TextCell
  | ErrorCell
  | RichTextCell;

export type DataValidationType =
  | 'list'
  | 'whole'
  | 'decimal'
  | 'textLength'
  | 'date'
  | 'time'
  | 'custom';

export type SheetState = 'visible' | 'hidden' | 'veryHidden';

export type DataValidationOperator =
  | 'between'
  | 'notBetween'
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'lessThan'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual';

export interface CellValidation {
  range: string;
  type?: DataValidationType;
  operator?: DataValidationOperator;
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
}

export interface ConditionalFormatStyle {
  background?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
}

export type ConditionalFormatOperator =
  | 'greaterThan'
  | 'greaterThanOrEqual'
  | 'lessThan'
  | 'lessThanOrEqual'
  | 'equal'
  | 'notEqual'
  | 'between'
  | 'notBetween';

export type ConditionalFormatValue = number | string | { formula: string };

export interface CellValueConditionalFormat {
  type: 'cellValue';
  range: string;
  operator: ConditionalFormatOperator;
  value: ConditionalFormatValue;
  value2?: ConditionalFormatValue;
  style: ConditionalFormatStyle;
}

export interface ExpressionConditionalFormat {
  type: 'expression';
  range: string;
  formula: string;
  style: ConditionalFormatStyle;
}

export interface ColorScaleConditionalFormat {
  type: 'colorScale';
  range: string;
  colors: [string, string] | [string, string, string];
}

export type ConditionalFormatThreshold =
  | { type: 'min' | 'max'; value?: never }
  | { type: 'num' | 'percent' | 'percentile' | 'formula'; value: number | string };

export interface DataBarConditionalFormat {
  type: 'dataBar';
  range: string;
  color?: string;
  min?: ConditionalFormatThreshold;
  max?: ConditionalFormatThreshold;
  showValue?: boolean;
}

export type IconSetName =
  | '3Arrows'
  | '3ArrowsGray'
  | '3Flags'
  | '3TrafficLights1'
  | '3TrafficLights2'
  | '3Signs'
  | '3Symbols'
  | '3Symbols2'
  | '4Arrows'
  | '4ArrowsGray'
  | '4RedToBlack'
  | '4Rating'
  | '4TrafficLights'
  | '5Arrows'
  | '5ArrowsGray'
  | '5Rating'
  | '5Quarters';

export interface IconSetConditionalFormat {
  type: 'iconSet';
  range: string;
  iconSet: IconSetName;
  thresholds?: ConditionalFormatThreshold[];
  reverse?: boolean;
  showValue?: boolean;
}

export type ConditionalFormat =
  | CellValueConditionalFormat
  | ExpressionConditionalFormat
  | ColorScaleConditionalFormat
  | DataBarConditionalFormat
  | IconSetConditionalFormat;

export interface AutoFilter {
  range: string;
}

export interface ExternalHyperlink {
  range: string;
  url: string;
  location?: never;
  tooltip?: string;
  display?: string;
}

export interface InternalHyperlink {
  range: string;
  location: string;
  url?: never;
  tooltip?: string;
  display?: string;
}

export type Hyperlink = ExternalHyperlink | InternalHyperlink;

export interface SheetView {
  tabColor?: string;
  rightToLeft?: boolean;
  showGridLines?: boolean;
  zoom?: number;
}

export interface PageMargins {
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  header?: number;
  footer?: number;
}

export type PaperSize = 'letter' | 'tabloid' | 'legal' | 'a3' | 'a4' | 'a5' | number;

export interface PageSetup {
  orientation?: 'portrait' | 'landscape';
  paperSize?: PaperSize;
  scale?: number;
  fitToWidth?: number;
  fitToHeight?: number;
  margins?: PageMargins;
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
  printGridLines?: boolean;
  header?: string;
  footer?: string;
  printArea?: string;
  printTitleRows?: string;
  printTitleColumns?: string;
}

export interface PasswordHash {
  algorithmName: string;
  hashValue: string;
  saltValue: string;
  spinCount: number;
}

export interface SheetProtection {
  password?: string;
  passwordHash?: string | PasswordHash;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  objects?: boolean;
  scenarios?: boolean;
}

export interface WorkbookProtection {
  password?: string;
  passwordHash?: string | PasswordHash;
  lockStructure?: boolean;
  lockWindows?: boolean;
}

export interface Note {
  cell: string;
  text: string;
  author?: string;
  width?: number;
  height?: number;
  visible?: boolean;
}

export type TableStyle =
  | `TableStyleLight${number}`
  | `TableStyleMedium${number}`
  | `TableStyleDark${number}`;

export type TotalsRowFunction =
  | 'sum'
  | 'average'
  | 'count'
  | 'countNums'
  | 'max'
  | 'min'
  | 'stdDev'
  | 'var';

export interface TableOptions {
  name: string;
  style?: TableStyle;
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  totalsRow?: Record<string, TotalsRowFunction | { label: string }>;
}

export interface TableDefinition extends TableOptions {
  range: string;
}

export interface DefinedNameInput {
  name: string;
  refersTo: string;
  sheet?: string;
  hidden?: boolean;
}

export interface SheetLayout {
  freezePane?: { row?: number; col?: number };
  columnWidths?: number[];
  rowHeights?: Record<number, number>;
  hiddenRows?: number[];
  hiddenColumns?: number[];
  rowOutlineLevels?: Record<number, number>;
  columnOutlineLevels?: Record<number, number>;
}

export interface CellStyle<Border extends CellBorder = CellBorder> {
  background?: string;
  border?: Border;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  textRotation?: number;
  indent?: number;
  shrinkToFit?: boolean;
  numberFormat?: string;
  locked?: boolean;
  hidden?: boolean;
}
