export type ExcelDataType = 'b' | 'n' | 'e' | 's' | 'd' | 'z';

export type NumberFormat = string | number;

export type BookType = 'xlsx' | 'xls' | 'biff8' | 'csv';

export interface CellAddress {
  c: number;
  r: number;
}

export interface Range {
  s: CellAddress;
  e: CellAddress;
}

export interface Hyperlink {
  Target: string;
  Tooltip?: string;
}

export interface Comment {
  a?: string;
  t: string;
  T?: boolean;
}

export interface Comments extends Array<Comment> {
  hidden?: boolean;
}

export interface CellObject {
  v?: string | number | boolean | Date;
  w?: string;
  t: ExcelDataType;
  f?: string;
  F?: string;
  D?: boolean;
  r?: unknown;
  h?: string;
  c?: Comments;
  z?: NumberFormat;
  l?: Hyperlink;
  s?: unknown;
}

export interface ColInfo {
  hidden?: boolean;
  width?: number;
  wpx?: number;
  wch?: number;
  level?: number;
  MDW?: number;
}

export interface RowInfo {
  hidden?: boolean;
  hpx?: number;
  hpt?: number;
  level?: number;
}

export interface MarginInfo {
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  header?: number;
  footer?: number;
}

export interface AutoFilterInfo {
  ref: string;
}

export interface WorkSheet {
  [cell: string]: any;
  '!ref'?: string;
  '!merges'?: Range[];
  '!cols'?: ColInfo[];
  '!rows'?: RowInfo[];
  '!autofilter'?: AutoFilterInfo;
  '!margins'?: MarginInfo;
}

export interface Properties {
  Title?: string;
  Subject?: string;
  Author?: string;
  Manager?: string;
  Company?: string;
  Category?: string;
  Keywords?: string;
  Comments?: string;
  LastAuthor?: string;
  CreatedDate?: Date;
}

export interface FullProperties extends Properties {
  ModifiedDate?: Date;
  Application?: string;
  SheetNames?: string[];
}

export interface SheetProps {
  name?: string;
  Hidden?: 0 | 1 | 2;
}

export interface DefinedName {
  Name: string;
  Ref: string;
  Sheet?: number;
  Hidden?: boolean;
  Comment?: string;
}

export interface WorkbookProperties {
  date1904?: boolean;
}

export interface WBProps {
  Sheets?: SheetProps[];
  Names?: DefinedName[];
  WBProps?: WorkbookProperties;
}

export interface WorkBook {
  SheetNames: string[];
  Sheets: { [sheet: string]: WorkSheet };
  Props?: FullProperties;
  Workbook?: WBProps;
  bookType?: BookType;
}

export interface DateNFOption {
  dateNF?: NumberFormat;
}

export interface UTCOption {
  UTC?: boolean;
}

export interface CommonOptions {
  cellDates?: boolean;
  sheetStubs?: boolean;
  cellStyles?: boolean;
}

export type ReadType = 'base64' | 'binary' | 'buffer' | 'file' | 'array' | 'string';

export interface ParsingOptions extends CommonOptions, UTCOption {
  type?: ReadType;
  cellFormula?: boolean;
  cellHTML?: boolean;
  cellNF?: boolean;
  cellText?: boolean;
  dateNF?: string;
  FS?: string;
  sheetRows?: number;
  bookProps?: boolean;
  bookSheets?: boolean;
  sheets?: number | string | Array<number | string>;
  raw?: boolean;
  xlfn?: boolean;
  maxCells?: number;
  maxPartBytes?: number;
  maxTotalBytes?: number;
  maxSheets?: number;
}

export type WriteType = 'base64' | 'binary' | 'buffer' | 'file' | 'array' | 'string';

export interface WritingOptions extends CommonOptions {
  type?: WriteType;
  bookType?: BookType;
  bookSST?: boolean;
  compression?: boolean;
  Props?: Properties;
  sheet?: string | number;
  FS?: string;
  RS?: string;
}

export interface Sheet2CSVOpts extends DateNFOption {
  FS?: string;
  RS?: string;
  strip?: boolean;
  blankrows?: boolean;
  skipHidden?: boolean;
  forceQuotes?: boolean;
  rawNumbers?: boolean;
}

export interface Sheet2HTMLOpts {
  id?: string;
  editable?: boolean;
  header?: string;
  footer?: string;
}

export interface Sheet2JSONOpts extends DateNFOption, UTCOption {
  header?: 'A' | number | string[];
  range?: number | string | Range;
  blankrows?: boolean;
  defval?: unknown;
  raw?: boolean;
  skipHidden?: boolean;
  rawNumbers?: boolean;
}

export interface Sheet2FormulaOpts {
  values?: boolean;
}

export interface OriginOption {
  origin?: number | string | CellAddress;
}

export interface AOA2SheetOpts extends CommonOptions, UTCOption, DateNFOption {
  nullError?: boolean;
  date1904?: boolean;
}

export interface SheetAOAOpts extends AOA2SheetOpts, OriginOption {}

export interface JSON2SheetOpts extends CommonOptions, UTCOption, DateNFOption, OriginOption {
  header?: string[];
  skipHeader?: boolean;
  nullError?: boolean;
}

export interface Table2SheetOpts extends DateNFOption {
  raw?: boolean;
  display?: boolean;
  cellDates?: boolean;
}

export interface Table2BookOpts extends Table2SheetOpts {
  sheet?: string;
}
