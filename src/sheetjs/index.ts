import { dateParts } from '../format/date';
import {
  decode_cell,
  decode_col,
  decode_range,
  decode_row,
  encode_cell,
  encode_col,
  encode_range,
  encode_row,
  split_cell,
} from './address';
import {
  book_append_sheet,
  book_new,
  book_set_sheet_visibility,
  cell_add_comment,
  cell_set_hyperlink,
  cell_set_internal_link,
  cell_set_number_format,
  sheet_get_cell,
  sheet_new,
  sheet_set_array_formula,
  table_to_book,
  table_to_sheet,
} from './book';
import { aoa_to_sheet, json_to_sheet, sheet_add_aoa, sheet_add_json } from './build';
import { format_cell, isDateFormat, ssfFormat } from './cells';
import type { SsfOptions } from './cells';
import {
  sheet_to_csv,
  sheet_to_formulae,
  sheet_to_html,
  sheet_to_json,
  sheet_to_txt,
} from './export';
import {
  read,
  readFile,
  set_cptable,
  set_fs,
  write,
  writeFile,
  writeFileXLSX,
  writeXLSX,
} from './io';
import type { NumberFormat } from './types';

export interface SSFDateCode {
  D: number;
  T: number;
  u: number;
  y: number;
  m: number;
  d: number;
  H: number;
  M: number;
  S: number;
  q: number;
}

const parse_date_code = (
  serial: number,
  options: { date1904?: boolean } = {}
): SSFDateCode | null => {
  const parts = dateParts(serial, options.date1904 === true, undefined);
  if (!parts) return null;
  return {
    D: parts.elapsedDays,
    T: parts.hours * 3600 + parts.minutes * 60 + parts.seconds,
    u: parts.fraction,
    y: parts.year,
    m: parts.month,
    d: parts.day,
    H: parts.hours,
    M: parts.minutes,
    S: parts.seconds,
    q: parts.weekday,
  };
};

export const SSF = {
  format: (format: NumberFormat, value: unknown, options?: SsfOptions): string =>
    ssfFormat(format, value, options),
  is_date: (format: NumberFormat): boolean => isDateFormat(format),
  parse_date_code,
};

export const utils = {
  encode_col,
  encode_row,
  encode_cell,
  encode_range,
  decode_col,
  decode_row,
  decode_cell,
  decode_range,
  split_cell,
  format_cell,
  sheet_new,
  sheet_add_aoa,
  sheet_add_json,
  aoa_to_sheet,
  json_to_sheet,
  table_to_sheet,
  table_to_book,
  sheet_to_csv,
  sheet_to_txt,
  sheet_to_json,
  sheet_to_html,
  sheet_to_formulae,
  sheet_to_row_object_array: sheet_to_json,
  sheet_get_cell,
  book_new,
  book_append_sheet,
  book_set_sheet_visibility,
  cell_set_number_format,
  cell_set_hyperlink,
  cell_set_internal_link,
  cell_add_comment,
  sheet_set_array_formula,
  consts: { SHEET_VISIBLE: 0, SHEET_HIDDEN: 1, SHEET_VERY_HIDDEN: 2 } as const,
};

export { read, readFile, write, writeFile, writeFileXLSX, writeXLSX, set_fs, set_cptable };
export { readFile as readFileSync, writeFile as writeFileSync };
export { parsedToSheetJs } from './from-parsed';
export { sheetJsToExcelData } from './to-excel-data';
export type { SheetJsWriterInput } from './to-excel-data';
export type { FileSystemLike, ReadInput } from './io';
export type { SsfOptions } from './cells';
export type {
  AOA2SheetOpts,
  AutoFilterInfo,
  BookType,
  CellAddress,
  CellObject,
  ColInfo,
  Comment,
  Comments,
  CommonOptions,
  DateNFOption,
  DefinedName,
  ExcelDataType,
  FullProperties,
  Hyperlink,
  JSON2SheetOpts,
  MarginInfo,
  NumberFormat,
  OriginOption,
  ParsingOptions,
  Properties,
  Range,
  ReadType,
  RowInfo,
  Sheet2CSVOpts,
  Sheet2FormulaOpts,
  Sheet2HTMLOpts,
  Sheet2JSONOpts,
  SheetAOAOpts,
  SheetProps,
  Table2BookOpts,
  Table2SheetOpts,
  UTCOption,
  WBProps,
  WorkBook,
  WorkbookProperties,
  WorkSheet,
  WriteType,
  WritingOptions,
} from './types';

export default {
  read,
  readFile,
  readFileSync: readFile,
  write,
  writeFile,
  writeFileSync: writeFile,
  writeFileXLSX,
  writeXLSX,
  utils,
  SSF,
  set_fs,
  set_cptable,
};
