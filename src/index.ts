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
export type { StreamedRow, StreamSheetRowsOptions } from './reader/stream';
export { Workbook } from './workbook';
export type { WorkbookMetadata } from './workbook';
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
