import { dateToExcelSerial } from '../core/date-utils';
import { formatCellValue } from '../format';
import type { ParsedCell, ParsedSheet, ParsedWorkbook } from '../reader';
import { decode_range, encode_cell, encode_range } from './address';
import { DEFAULT_DATE_FORMAT, ERROR_CODE, localToUtc } from './cells';
import { escapeHtml } from './export';
import type {
  CellObject,
  ColInfo,
  FullProperties,
  ParsingOptions,
  Range,
  RowInfo,
  WBProps,
  WorkBook,
  WorkSheet,
} from './types';

const MAX_DIGIT_WIDTH = 6;

const DAYS_FROM_1900_TO_1904 = 1462;

const widthToPixels = (width: number): number =>
  Math.floor((width + Math.round(128 / MAX_DIGIT_WIDTH) / 256) * MAX_DIGIT_WIDTH);

const pixelsToCharacters = (pixels: number): number =>
  Math.floor(((pixels - 5) / MAX_DIGIT_WIDTH) * 100 + 0.5) / 100;

const convertCell = (
  cell: ParsedCell,
  numberFormat: string | undefined,
  options: ParsingOptions,
  date1904: boolean
): CellObject | undefined => {
  const formula =
    options.cellFormula !== false && cell.formula
      ? options.xlfn
        ? cell.formula
        : cell.formula.replace(/_xlfn\./g, '')
      : undefined;
  const stubs = options.sheetStubs;
  const isDate = cell.type === 'date';
  let format = numberFormat ?? (isDate ? DEFAULT_DATE_FORMAT : 'General');
  if (format === DEFAULT_DATE_FORMAT && options.dateNF) format = options.dateNF;
  let converted: CellObject;
  let shown: string | number | boolean = '';

  switch (cell.type) {
    case 'empty':
      if (!stubs) return undefined;
      converted = formula === undefined ? { t: 'z' } : { t: 'z', f: formula, v: 0 };
      if (options.cellNF) converted.z = format;
      return converted;
    case 'error':
      converted = { t: 'e', v: ERROR_CODE[cell.value] };
      break;
    case 'date': {
      const serial = dateToExcelSerial(cell.value) - (date1904 ? DAYS_FROM_1900_TO_1904 : 0);
      converted = options.cellDates ? { t: 'd', v: localToUtc(cell.value) } : { t: 'n', v: serial };
      shown = serial;
      break;
    }
    case 'string':
      converted = { t: 's', v: cell.value };
      if (options.cellHTML !== false) converted.h = escapeHtml(cell.value);
      shown = cell.value;
      break;
    case 'number':
      converted = { t: 'n', v: cell.value };
      shown = cell.value;
      break;
    default:
      converted = { t: 'b', v: cell.value };
      shown = cell.value;
  }
  if (formula !== undefined) converted.f = formula;
  if (options.cellNF) converted.z = format;
  if (options.cellText !== false) {
    converted.w = cell.type === 'error' ? cell.value : formatCellValue(shown, format, { date1904 });
  }
  return converted;
};

const columnInfo = (sheet: ParsedSheet): ColInfo[] | undefined => {
  const columns: ColInfo[] = [];
  sheet.columnWidths?.forEach((width, index) => {
    if (width === undefined || width === null) return;
    const pixels = widthToPixels(width);
    columns[index] = { width, wpx: pixels, wch: pixelsToCharacters(pixels), MDW: MAX_DIGIT_WIDTH };
  });
  sheet.hiddenColumns?.forEach(index => {
    columns[index] = { ...columns[index], hidden: true };
  });
  Object.entries(sheet.columnOutlineLevels ?? {}).forEach(([index, level]) => {
    columns[Number(index)] = { ...columns[Number(index)], level };
  });
  return columns.length > 0 ? columns : undefined;
};

const rowInfo = (sheet: ParsedSheet): RowInfo[] | undefined => {
  const rows: RowInfo[] = [];
  Object.entries(sheet.rowHeights ?? {}).forEach(([index, height]) => {
    rows[Number(index)] = { hpt: height, hpx: height };
  });
  sheet.hiddenRows?.forEach(index => {
    rows[index] = { ...rows[index], hidden: true };
  });
  Object.entries(sheet.rowOutlineLevels ?? {}).forEach(([index, level]) => {
    rows[Number(index)] = { ...rows[Number(index)], level };
  });
  return rows.length > 0 ? rows : undefined;
};

const linkCells = (worksheet: WorkSheet, sheet: ParsedSheet): void => {
  for (const link of sheet.hyperlinks ?? []) {
    const range = decode_range(link.range);
    const target = link.url ?? `#${link.location}`;
    for (let row = range.s.r; row <= range.e.r; row++) {
      for (let column = range.s.c; column <= range.e.c; column++) {
        const address = encode_cell({ r: row, c: column });
        const cell = (worksheet[address] as CellObject | undefined) ?? { t: 'z' };
        cell.l =
          link.tooltip === undefined
            ? { Target: target }
            : { Target: target, Tooltip: link.tooltip };
        worksheet[address] = cell;
      }
    }
  }
};

const convertSheet = (
  sheet: ParsedSheet,
  options: ParsingOptions,
  date1904: boolean
): WorkSheet => {
  const worksheet: WorkSheet = {};
  const styles = sheet.styles ?? {};
  const rowLimit = options.sheetRows && options.sheetRows > 0 ? options.sheetRows : Infinity;
  const full: Range = { s: { r: Infinity, c: Infinity }, e: { r: -1, c: -1 } };
  let lastKeptRow = -1;

  sheet.data.forEach((row, rowIndex) => {
    if (!row) return;
    full.s.r = Math.min(full.s.r, rowIndex);
    full.e.r = Math.max(full.e.r, rowIndex);
    row.forEach((cell, columnIndex) => {
      const style = styles[`${rowIndex}-${columnIndex}`];
      const isReal =
        cell.type !== 'empty' ||
        cell.formula !== undefined ||
        style !== undefined ||
        columnIndex === row.length - 1;
      if (!isReal) return;
      full.s.c = Math.min(full.s.c, columnIndex);
      full.e.c = Math.max(full.e.c, columnIndex);
      if (rowIndex >= rowLimit) return;
      lastKeptRow = Math.max(lastKeptRow, rowIndex);
      const converted = convertCell(cell, style?.numberFormat, options, date1904);
      if (converted) worksheet[cell.coordinate] = converted;
    });
  });

  if (full.e.r >= 0 && full.e.c >= 0) {
    if (full.e.r >= rowLimit) {
      worksheet['!fullref'] = encode_range(full);
      const end = Math.max(
        full.s.r,
        Math.min(rowLimit - 1, lastKeptRow < 0 ? full.s.r : lastKeptRow)
      );
      worksheet['!ref'] = encode_range({ s: full.s, e: { r: end, c: full.e.c } });
    } else {
      worksheet['!ref'] = encode_range(full);
    }
  }
  if (sheet.mergeCells?.length) worksheet['!merges'] = sheet.mergeCells.map(decode_range);
  if (sheet.autoFilter) worksheet['!autofilter'] = { ref: sheet.autoFilter.range };
  if (sheet.pageSetup?.margins) worksheet['!margins'] = { ...sheet.pageSetup.margins };
  if (options.cellStyles) {
    const columns = columnInfo(sheet);
    const rows = rowInfo(sheet);
    if (columns) worksheet['!cols'] = columns;
    if (rows) worksheet['!rows'] = rows;
  }
  linkCells(worksheet, sheet);
  return worksheet;
};

const propertiesOf = (metadata: ParsedWorkbook['metadata']): FullProperties => {
  const properties: FullProperties = {};
  if (metadata.title) properties.Title = metadata.title;
  if (metadata.subject) properties.Subject = metadata.subject;
  if (metadata.creator) properties.Author = metadata.creator;
  if (metadata.created) properties.CreatedDate = new Date(metadata.created);
  if (metadata.modified) properties.ModifiedDate = new Date(metadata.modified);
  return properties;
};

const selectedSheets = (names: string[], wanted: ParsingOptions['sheets']): Set<number> => {
  if (wanted === undefined || wanted === null) return new Set(names.keys());
  const list = Array.isArray(wanted) ? wanted : [wanted];
  return new Set(
    list
      .map(entry => (typeof entry === 'number' ? entry : names.indexOf(entry)))
      .filter(index => index >= 0 && index < names.length)
  );
};

export function parsedToSheetJs(parsed: ParsedWorkbook, settings: ParsingOptions = {}): WorkBook {
  const options = settings.cellStyles ? { ...settings, cellNF: true, sheetStubs: true } : settings;
  const names = parsed.sheets.map(sheet => sheet.name);
  const properties = propertiesOf(parsed.metadata);
  if (options.bookSheets) return { SheetNames: names } as WorkBook;
  if (options.bookProps) return { Props: properties } as WorkBook;

  const wanted = selectedSheets(names, options.sheets);
  const sheets: WorkBook['Sheets'] = {};
  parsed.sheets.forEach((sheet, index) => {
    if (wanted.has(index))
      sheets[sheet.name] = convertSheet(sheet, options, parsed.date1904 === true);
  });

  const book: WBProps = {
    Sheets: parsed.sheets.map(sheet => ({
      name: sheet.name,
      Hidden: sheet.state === 'veryHidden' ? 2 : sheet.state === 'hidden' ? 1 : 0,
    })),
  };
  if (parsed.date1904) book.WBProps = { date1904: true };
  if (parsed.definedNames?.length) {
    book.Names = parsed.definedNames.map(name => ({
      Name: name.name,
      Ref: name.refersTo,
      ...(name.sheet !== undefined && names.includes(name.sheet)
        ? { Sheet: names.indexOf(name.sheet) }
        : {}),
      ...(name.hidden ? { Hidden: true } : {}),
    }));
  }
  return { SheetNames: names, Sheets: sheets, Props: properties, Workbook: book, bookType: 'xlsx' };
}
