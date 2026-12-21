import { ExcelBridgeError } from '../core/errors';

export const ROW_HEADER = 0x0000;
export const CELL_BLANK = 0x0001;
export const CELL_RK = 0x0002;
export const CELL_ERROR = 0x0003;
export const CELL_BOOL = 0x0004;
export const CELL_REAL = 0x0005;
export const CELL_STRING = 0x0006;
export const CELL_SHARED_STRING = 0x0007;
export const FORMULA_STRING = 0x0008;
export const FORMULA_NUMBER = 0x0009;
export const FORMULA_BOOL = 0x000a;
export const FORMULA_ERROR = 0x000b;
export const SHORT_BLANK = 0x000c;
export const SHORT_RK = 0x000d;
export const SHORT_ERROR = 0x000e;
export const SHORT_BOOL = 0x000f;
export const SHORT_REAL = 0x0010;
export const SHORT_STRING = 0x0011;
export const SHORT_SHARED_STRING = 0x0012;
export const SHARED_STRING_ITEM = 0x0013;
export const FONT = 0x002b;
export const NUMBER_FORMAT = 0x002c;
export const FILL = 0x002d;
export const BORDER = 0x002e;
export const XF = 0x002f;
export const CELL_STYLE = 0x0030;
export const COLUMN_INFO = 0x003c;
export const SHORT_RICH_STRING = 0x003d;
export const CELL_RICH_STRING = 0x003e;
export const FILE_VERSION = 0x0080;
export const BEGIN_SHEET = 0x0081;
export const END_SHEET = 0x0082;
export const BEGIN_BOOK = 0x0083;
export const END_BOOK = 0x0084;
export const BEGIN_SHEET_VIEWS = 0x0085;
export const END_SHEET_VIEWS = 0x0086;
export const BEGIN_BOOK_VIEWS = 0x0087;
export const END_BOOK_VIEWS = 0x0088;
export const BEGIN_SHEET_VIEW = 0x0089;
export const END_SHEET_VIEW = 0x008a;
export const BEGIN_SHEET_LIST = 0x008f;
export const END_SHEET_LIST = 0x0090;
export const BEGIN_SHEET_DATA = 0x0091;
export const END_SHEET_DATA = 0x0092;
export const SHEET_DIMENSION = 0x0094;
export const PANE = 0x0097;
export const WORKBOOK_PROPERTIES = 0x0099;
export const SHEET_ENTRY = 0x009c;
export const BOOK_VIEW = 0x009e;
export const BEGIN_SHARED_STRINGS = 0x009f;
export const END_SHARED_STRINGS = 0x00a0;
export const MERGE_CELL = 0x00b0;
export const BEGIN_MERGE_CELLS = 0x00b1;
export const END_MERGE_CELLS = 0x00b2;
export const BEGIN_STYLE_SHEET = 0x0116;
export const END_STYLE_SHEET = 0x0117;
export const BEGIN_COLUMN_INFOS = 0x0186;
export const END_COLUMN_INFOS = 0x0187;
export const BEGIN_DIFFERENTIAL_FORMATS = 0x01f9;
export const END_DIFFERENTIAL_FORMATS = 0x01fa;
export const BEGIN_TABLE_STYLES = 0x01fc;
export const END_TABLE_STYLES = 0x01fd;
export const BEGIN_FILLS = 0x025b;
export const END_FILLS = 0x025c;
export const BEGIN_FONTS = 0x0263;
export const END_FONTS = 0x0264;
export const BEGIN_BORDERS = 0x0265;
export const END_BORDERS = 0x0266;
export const BEGIN_NUMBER_FORMATS = 0x0267;
export const END_NUMBER_FORMATS = 0x0268;
export const BEGIN_CELL_XFS = 0x0269;
export const END_CELL_XFS = 0x026a;
export const BEGIN_CELL_STYLES = 0x026b;
export const END_CELL_STYLES = 0x026c;
export const BEGIN_CELL_STYLE_XFS = 0x0272;
export const END_CELL_STYLE_XFS = 0x0273;

export const BINARY_WORKBOOK_CONTENT_TYPE =
  'application/vnd.ms-excel.sheet.binary.macroEnabled.main';

export const ERROR_CODES: Record<number, string> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
  0x2b: '#GETTING_DATA',
};

export const invalidXlsb = (message: string): ExcelBridgeError =>
  new ExcelBridgeError('INVALID_FILE', message);
