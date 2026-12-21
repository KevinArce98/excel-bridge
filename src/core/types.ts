import type { EXCEL_ERRORS } from './cells';
import type { BorderSide, BorderSideName, CellBorder } from './borders';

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

export type DataBarThreshold =
  | ConditionalFormatThreshold
  | { type: 'autoMin' | 'autoMax'; value?: never };

export type DataBarAxisPosition = 'automatic' | 'middle' | 'none';

export type DataBarDirection = 'context' | 'leftToRight' | 'rightToLeft';

export interface DataBarOptions {
  color?: string;
  min?: DataBarThreshold;
  max?: DataBarThreshold;
  showValue?: boolean;
  gradient?: boolean;
  borderColor?: string;
  negativeFillColor?: string;
  negativeBorderColor?: string;
  axisColor?: string;
  axisPosition?: DataBarAxisPosition;
  direction?: DataBarDirection;
  minLength?: number;
  maxLength?: number;
}

export interface DataBarConditionalFormat extends DataBarOptions {
  type: 'dataBar';
  range: string;
  readonly extension?: ConditionalFormatExtension;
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
  | '3Stars'
  | '3Triangles'
  | '4Arrows'
  | '4ArrowsGray'
  | '4RedToBlack'
  | '4Rating'
  | '4TrafficLights'
  | '5Arrows'
  | '5ArrowsGray'
  | '5Rating'
  | '5Quarters'
  | '5Boxes';

export interface IconSetIcon {
  set: IconSetName | 'NoIcons';
  index: number;
}

export interface IconSetOptions {
  iconSet: IconSetName;
  thresholds?: ConditionalFormatThreshold[];
  reverse?: boolean;
  showValue?: boolean;
  icons?: IconSetIcon[];
}

export interface IconSetConditionalFormat extends IconSetOptions {
  type: 'iconSet';
  range: string;
  readonly extension?: ConditionalFormatExtension;
}

export interface FormatExtensionSheet {
  readonly counters: { readonly counts: Record<string, number> };
  rules: string;
  list?: (rules: string) => string;
}

export interface ConditionalFormatExtension {
  readonly kind: 'excel2010';
  readonly write: (
    format: DataBarConditionalFormat | IconSetConditionalFormat,
    priority: number,
    sqref: string,
    sheet: FormatExtensionSheet
  ) => string;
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

export type TotalsRowValue = TotalsRowFunction | { label: string } | { formula: string };

export interface TableOptions {
  name: string;
  style?: TableStyle | 'none' | (string & {});
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  totalsRow?: Record<string, TotalsRowValue>;
  calculatedColumns?: Record<string, string>;
}

export type TableStyleElementName =
  | 'wholeTable'
  | 'headerRow'
  | 'totalRow'
  | 'firstColumn'
  | 'lastColumn'
  | 'firstRowStripe'
  | 'secondRowStripe'
  | 'firstColumnStripe'
  | 'secondColumnStripe'
  | 'firstHeaderCell'
  | 'lastHeaderCell'
  | 'firstTotalCell'
  | 'lastTotalCell';

export type TableStyleBorderSides = {
  [side in BorderSideName | 'horizontal' | 'vertical']?: BorderSide;
} & { style?: never; color?: never };

export type TableStyleBorder = boolean | BorderSide | TableStyleBorderSides;

export interface TableStyleElement {
  background?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  border?: TableStyleBorder;
}

export type TableStyleElements = Partial<Record<TableStyleElementName, TableStyleElement>>;

export interface TableStyleDefinition {
  name: string;
  elements: TableStyleElements;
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

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';

export type ChartLegendPosition = 'top' | 'bottom' | 'left' | 'right' | 'topRight';

export interface ChartSeriesName {
  formula: string;
  result?: string;
}

export interface ChartSeries {
  name?: string | ChartSeriesName;
  values: string;
  categories?: string;
  color?: string;
  type?: 'column' | 'line' | 'area';
  secondaryAxis?: boolean;
}

export interface ChartAxis {
  title?: string;
  numberFormat?: string;
  gridlines?: boolean;
  min?: number;
  max?: number;
}

export interface ChartDataLabels {
  value?: boolean;
  percent?: boolean;
  category?: boolean;
  seriesName?: boolean;
}

export interface ChartDefinition {
  type: ChartType;
  series: ChartSeries[];
  title?: string;
  legend?: ChartLegendPosition | false;
  stacked?: boolean | 'percent';
  xAxis?: ChartAxis;
  yAxis?: ChartAxis;
  secondaryYAxis?: ChartAxis;
  dataLabels?: ChartDataLabels;
  colors?: string[];
  gapWidth?: number;
  holeSize?: number;
  markers?: boolean;
  lines?: boolean;
  smooth?: boolean;
}

export interface ChartOptions extends Omit<ChartDefinition, 'series'> {
  series?: ChartSeries[];
  data?: string;
  seriesBy?: 'columns' | 'rows';
  width?: number;
  height?: number;
  name?: string;
  description?: string;
}

export type PivotSummarize =
  | 'sum'
  | 'count'
  | 'average'
  | 'max'
  | 'min'
  | 'product'
  | 'countNums'
  | 'stdDev'
  | 'stdDevp'
  | 'var'
  | 'varp';

export type PivotTableStyle =
  | `PivotStyleLight${number}`
  | `PivotStyleMedium${number}`
  | `PivotStyleDark${number}`;

export interface PivotValueField {
  field: string;
  summarize?: PivotSummarize;
  name?: string;
  numberFormat?: string;
}

export interface PivotTableOptions {
  name: string;
  source: string;
  target: string;
  rows: string[];
  columns?: string[];
  values: PivotValueField[];
  filters?: string[];
  style?: PivotTableStyle;
  showGrandTotals?: boolean;
}

export interface PivotTableDefinition extends PivotTableOptions {
  columns: string[];
  filters: string[];
  values: Array<PivotValueField & { summarize: PivotSummarize; name: string }>;
}

export interface ThreadedCommentReply {
  author: string;
  text: string;
  date?: Date;
}

export interface ThreadedCommentOptions {
  author: string;
  text: string;
  date?: Date;
  replies?: ThreadedCommentReply[];
  resolved?: boolean;
}

export interface ThreadedComment extends ThreadedCommentOptions {
  cell: string;
}
