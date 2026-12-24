export { ExcelReader, parseExcel } from './reader';
export type {
  ExcelReaderOptions,
  ParsedCell,
  ParsedStringCell,
  ParsedNumberCell,
  ParsedBooleanCell,
  ParsedDateCell,
  ParsedErrorCell,
  ParsedEmptyCell,
  ParsedRow,
  ParsedSheet,
  ParsedWorkbook,
} from './reader';
export { streamSheetRows } from './reader/stream';
export type { StreamedRow, StreamSheetRowsOptions, StyledCell } from './reader/stream';
export { readStreamStyles } from './reader/stream-styles';
export type { ReadStreamStylesPart } from './reader/stream-styles';
export { Workbook } from './workbook';
export type { WorkbookLoadOptions, WorkbookMetadata } from './workbook';
export { workbookCharts } from './workbook/charts';
export { workbookPivotTables } from './workbook/pivot-tables';
export { workbookThreadedComments } from './workbook/threaded-comments';
export { workbookFormatExtensions } from './workbook/format-extensions';
export { workbookUnknownParts } from './workbook/unknown-parts';
export type {
  WorkbookChartsPart,
  WorkbookFormatExtensionsPart,
  WorkbookParts,
  WorkbookPivotTablesPart,
  WorkbookThreadedCommentsPart,
  WorkbookUnknownPartsPart,
} from './workbook/parts';
export { fillTemplate, patchWorkbook } from './template';
export type { CellEdit, TemplateData, TemplateOptions, TemplateValue } from './template';

export {
  ExcelWriter,
  createExcelFile,
  createExcelFileBuffer,
  dataValidation,
  hyperlink,
} from './writer';
export type {
  ExcelWriterOptions,
  ExcelData,
  CellValidation,
  CellStyle,
  CellValue,
  FormulaCell,
  FormulaResult,
  TextCell,
  ErrorCell,
  ExcelErrorValue,
  SheetOptions,
  ConditionalFormat,
  DataValidationType,
  DataValidationOperator,
  AutoFilter,
  Hyperlink,
  HyperlinkOptions,
  SheetLayout,
  SheetState,
} from './writer';
export type {
  CellBorder,
  BorderSide,
  BorderSides,
  BorderLine,
  BorderLines,
  BorderSideName,
  BorderStyleName,
  ParsedBorder,
  ConditionalFormatStyle,
  ConditionalFormatOperator,
  CellValueConditionalFormat,
  ConditionalFormatValue,
  ExpressionConditionalFormat,
  ColorScaleConditionalFormat,
  ExternalHyperlink,
  InternalHyperlink,
  DefinedNameInput,
  PageMargins,
  PageSetup,
  PaperSize,
  SheetView,
} from './core/types';

export { NUMBER_FORMATS, currencyFormat } from './core/number-formats';
export type { CurrencyFormatOptions } from './core/number-formats';
export { definedNames, pageSetup, sheetView } from './setup';
export type { DefinedNamesPart, PageSetupPart, SheetViewPart } from './setup';
export { image } from './images';
export type { ImageOptions, SheetImage } from './images';

export { createExcelWorkbookStream, streamToBuffer } from './writer/stream';
export type { StreamingSheetInput } from './writer/stream';
export { sheetRules } from './rules';
export type { SheetRules, SheetRulesPart } from './rules';

export { dateToExcelSerial, excelSerialToDate, isDate, EXCEL_LIMITS } from './core/date-utils';

export { isExcelErrorValue } from './core/cells';

export { calculateColumnWidths } from './core/column-width';

import { coordinateToIndex, indexToCoordinate } from './core/cell-ref';
export { coordinateToIndex, indexToCoordinate };

import { ExcelReader as ReaderClass, parseExcel as parseFunction } from './reader';
import type { ExcelReaderOptions } from './reader';
import {
  ExcelWriter as WriterClass,
  createExcelFile as createFile,
  createExcelFileBuffer as createFileBuffer,
} from './writer';
import { Workbook as WorkbookClass } from './workbook';

export const ExcelBridge = {
  read: parseFunction,
  readFromFile: (file: File, options?: ExcelReaderOptions) => {
    const reader = new ReaderClass(options);
    return reader.parseFromFile(file);
  },

  write: createFile,
  writeBuffer: createFileBuffer,

  coordinateToIndex,
  indexToCoordinate,

  Writer: WriterClass,
  Reader: ReaderClass,
  Workbook: WorkbookClass,
};
export { ExcelBridgeError, isExcelBridgeError } from './core/errors';
export type { ExcelBridgeErrorCode, ExcelBridgeErrorOptions, ReaderLimitName } from './core/errors';

export { sheetToObjects } from './objects/read';
export type { ObjectCellValue, ReadColumn, SheetToObjectsOptions } from './objects/read';
export { objectsToSheet, objectsToStreamingSheet } from './objects/write';
export type {
  ObjectsToSheetOptions,
  ObjectsToStreamingSheetOptions,
  StreamingColumn,
  WriteColumn,
} from './objects/write';

export { readSheetWithSchema } from './objects/schema';
export type {
  ImportSchema,
  InferSchemaRow,
  ReadSheetWithSchemaOptions,
  SchemaRowError,
  SchemaRowErrorReason,
  SchemaField,
  SchemaFieldType,
  SchemaReadResult,
  StandardSchemaIssue,
  StandardSchemaResult,
  StandardSchemaV1,
} from './objects/schema';

export { tableToSheet } from './html/table';
export type {
  HtmlTableCellLike,
  HtmlTableLike,
  HtmlTableRowLike,
  TableToSheetOptions,
} from './html/table';

export { sheetToCsv } from './csv/write';
export type { SheetToCsvOptions } from './csv/write';
export { csvToRows } from './csv/read';
export type { CsvToRowsOptions } from './csv/read';

export { XLSX_CONTENT_TYPE } from './core/constants';
export { downloadXlsx } from './delivery/download';
export { toReadableStream, xlsxResponse } from './delivery/response';

export { tanStackTableToSheet } from './grid/tanstack';
export type {
  TanStackColumnLike,
  TanStackRowLike,
  TanStackRowModelLike,
  TanStackTableLike,
  TanStackTableToSheetOptions,
} from './grid/tanstack';
export { agGridToSheet } from './grid/ag-grid';
export type {
  AgGridApiLike,
  AgGridColumnLike,
  AgGridRowNodeLike,
  AgGridToSheetOptions,
} from './grid/ag-grid';
export { muiDataGridToSheet } from './grid/mui';
export type {
  MuiDataGridApiLike,
  MuiDataGridApiRefLike,
  MuiDataGridColumnLike,
  MuiDataGridToSheetOptions,
} from './grid/mui';
export type { GridToSheetOptions } from './grid/shared';
export { parseXls, parseXlsFromFile } from './xls';
export { detectSpreadsheetFormat } from './xls/detect';
export type { SpreadsheetFormat } from './xls/detect';
export { readImages } from './reader/images';
export type { ImageAnchorPoint, ParsedImage, ReadImagesPart } from './reader/images';
export { readNotes } from './reader/notes';
export type { ReadNotesPart } from './reader/notes';
export { readTables } from './reader/tables';
export type { ReadTablesPart } from './reader/tables';
export { readProtection } from './reader/protection';
export type { ReadProtectionPart } from './reader/protection';
export type {
  DeleteColumnsEdit,
  DeleteRowsEdit,
  DuplicateRowEdit,
  FillTemplateOptions,
  InsertColumnsEdit,
  InsertRowsEdit,
  LineEdit,
  PatchEdit,
} from './template';
export { note } from './notes';
export type { NoteOptions, SheetNote } from './notes';
export { table } from './tables';
export { tableStyle } from './tables/styles';
export type { TableStylePart } from './tables/styles';
export { dataBar, iconSet } from './conditional';
export { readFormatExtensions } from './reader/format-extensions';
export type { ReadFormatExtensionsPart } from './reader/format-extensions';
export type { SheetTable } from './tables';
export { sheetProtection, workbookProtection } from './protection';
export type { SheetProtectionPart, WorkbookProtectionPart } from './protection';
export type { PackageParts } from './writer';
export type {
  ConditionalFormatExtension,
  ConditionalFormatThreshold,
  DataBarAxisPosition,
  DataBarConditionalFormat,
  DataBarDirection,
  DataBarOptions,
  DataBarThreshold,
  FormatExtensionSheet,
  IconSetConditionalFormat,
  IconSetIcon,
  IconSetName,
  IconSetOptions,
  Note,
  PasswordHash,
  RichTextCell,
  RichTextRun,
  SheetProtection,
  TableDefinition,
  TableOptions,
  TableStyle,
  TableStyleBorder,
  TableStyleBorderSides,
  TableStyleDefinition,
  TableStyleElement,
  TableStyleElementName,
  TableStyleElements,
  TotalsRowFunction,
  TotalsRowValue,
  WorkbookProtection,
} from './core/types';
export { formatCellValue } from './format';
export type { FormatCellValueOptions, FormattableValue } from './format';
export { sheetToHtml } from './html/sheet';
export type { SheetToHtmlOptions } from './html/sheet';
export { chart } from './charts';
export type { SheetChart } from './charts';
export { readCharts } from './reader/charts';
export type { ChartPlacement, ParsedChart, ReadChartsPart } from './reader/charts';
export type {
  ChartAxis,
  ChartDataLabels,
  ChartDefinition,
  ChartLegendPosition,
  ChartOptions,
  ChartSeries,
  ChartSeriesName,
  ChartType,
} from './core/types';
export { pivotTable } from './pivot-tables';
export type { SheetPivotTable } from './pivot-tables';
export { threadedComment } from './threaded-comments';
export type { SheetThreadedComment } from './threaded-comments';
export { readPivotTables } from './reader/pivot-tables';
export type { ParsedPivotTable, ReadPivotTablesPart } from './reader/pivot-tables';
export { readThreadedComments } from './reader/threaded-comments';
export type { ReadThreadedCommentsPart } from './reader/threaded-comments';
export type {
  PivotSummarize,
  PivotTableDefinition,
  PivotTableOptions,
  PivotTableStyle,
  PivotValueField,
  ThreadedComment,
  ThreadedCommentOptions,
  ThreadedCommentReply,
} from './core/types';
export { parseXlsb, parseXlsbFromFile } from './xlsb/read';
export { createXlsb, createXlsbBuffer } from './xlsb/write';
export type { XlsbWriterOptions } from './xlsb/write';
export { parseOds, parseOdsFromFile, createOds, createOdsBuffer, ODS_CONTENT_TYPE } from './ods';
export type { OdsWriterOptions } from './ods';
export { createXls, createXlsBuffer, XLS_CONTENT_TYPE } from './xls/write';
export type { XlsWriterOptions } from './xls/write';
