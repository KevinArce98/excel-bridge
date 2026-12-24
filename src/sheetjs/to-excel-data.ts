import { isExcelErrorValue } from '../core/cells';
import { invalidInput } from '../core/errors';
import { prepareHyperlink } from '../core/hyperlinks';
import { MAX_ROW_HEIGHT } from '../core/row-height';
import type {
  CellStyle,
  CellValue,
  DefinedNameInput,
  FormulaResult,
  Hyperlink,
} from '../core/types';
import { resolveNumberFormat } from '../format';
import { definedNames, pageSetup } from '../setup';
import type { ExcelData, ExcelWriterOptions, SheetOptions } from '../writer';
import { encode_cell, encode_range, safe_decode_range } from './address';
import { ERROR_TEXT, utcToLocal } from './cells';
import type { CellObject, ColInfo, RowInfo, WorkBook, WorkSheet, WritingOptions } from './types';

const MAX_DIGIT_WIDTH = 6;
const MAX_COLUMN_WIDTH = 255;
const MAX_OUTLINE_LEVEL = 7;

const charactersToWidth = (characters: number): number =>
  Math.round(((characters * MAX_DIGIT_WIDTH + 5) / MAX_DIGIT_WIDTH) * 256) / 256;

const pixelsToCharacters = (pixels: number): number =>
  Math.floor(((pixels - 5) / MAX_DIGIT_WIDTH) * 100 + 0.5) / 100;

const columnWidthOf = (column: ColInfo): number | undefined => {
  const width =
    column.width ??
    (column.wpx !== undefined
      ? charactersToWidth(pixelsToCharacters(column.wpx))
      : column.wch !== undefined
        ? charactersToWidth(column.wch)
        : undefined);
  return width === undefined || !(width >= 0) ? undefined : Math.min(width, MAX_COLUMN_WIDTH);
};

const rowHeightOf = (row: RowInfo): number | undefined => {
  const height = row.hpt ?? row.hpx;
  return height === undefined || !(height > 0) ? undefined : Math.min(height, MAX_ROW_HEIGHT);
};

const outlineLevel = (level: number | undefined): number | undefined =>
  level !== undefined && level > 0 ? Math.min(Math.floor(level), MAX_OUTLINE_LEVEL) : undefined;

const errorValue = (cell: CellObject): FormulaResult | undefined => {
  const text = typeof cell.v === 'number' ? ERROR_TEXT[cell.v] : (cell.w ?? cell.v);
  return isExcelErrorValue(text) ? { error: text } : undefined;
};

const plainValue = (cell: CellObject): FormulaResult | undefined => {
  const { v } = cell;
  switch (cell.t) {
    case 'z':
      return undefined;
    case 'e':
      return errorValue(cell);
    case 's':
      return v === undefined || v === null ? undefined : String(v);
    case 'b':
      return v === undefined || v === null ? undefined : Boolean(v);
    case 'd': {
      if (v === undefined || v === null || typeof v === 'boolean') return undefined;
      const date = v instanceof Date ? v : new Date(v);
      return Number.isNaN(date.getTime()) ? undefined : utcToLocal(date);
    }
    case 'n':
      if (typeof v !== 'number') return v === undefined || v === null ? undefined : Number(v);
      if (Number.isFinite(v)) return v;
      return { error: Number.isNaN(v) ? '#VALUE!' : '#DIV/0!' };
    default:
      return v === null ? undefined : v;
  }
};

const cellValue = (cell: CellObject): CellValue => {
  const value = plainValue(cell);
  const formula = typeof cell.f === 'string' && cell.f !== '' ? cell.f : undefined;
  if (formula === undefined) return value ?? null;
  return value === undefined ? { formula } : { formula, result: value };
};

const numberFormatOf = (cell: CellObject): string | undefined => {
  if (cell.z === undefined || cell.z === null) return undefined;
  const format = resolveNumberFormat(cell.z);
  return format.toLowerCase() === 'general' ? undefined : format;
};

const hyperlinkOf = (cell: CellObject, address: string): Hyperlink | undefined => {
  const target = cell.l?.Target;
  if (typeof target !== 'string' || target === '') return undefined;
  const tooltip = cell.l?.Tooltip ? { tooltip: cell.l.Tooltip } : {};
  const link: Hyperlink = target.startsWith('#')
    ? { range: address, location: target.slice(1), ...tooltip }
    : { range: address, url: target, ...tooltip };
  try {
    prepareHyperlink(link);
    return link;
  } catch {
    return undefined;
  }
};

const layoutOf = (worksheet: WorkSheet): SheetOptions => {
  const options: SheetOptions = {};
  const columnWidths: number[] = [];
  const hiddenColumns: number[] = [];
  const columnOutlineLevels: Record<number, number> = {};
  (worksheet['!cols'] ?? []).forEach((column, index) => {
    if (!column) return;
    const width = columnWidthOf(column);
    if (width !== undefined) columnWidths[index] = width;
    if (column.hidden) hiddenColumns.push(index);
    const level = outlineLevel(column.level);
    if (level) columnOutlineLevels[index] = level;
  });
  const rowHeights: Record<number, number> = {};
  const hiddenRows: number[] = [];
  const rowOutlineLevels: Record<number, number> = {};
  (worksheet['!rows'] ?? []).forEach((row, index) => {
    if (!row) return;
    const height = rowHeightOf(row);
    if (height !== undefined) rowHeights[index] = height;
    if (row.hidden) hiddenRows.push(index);
    const level = outlineLevel(row.level);
    if (level) rowOutlineLevels[index] = level;
  });
  if (columnWidths.length) options.columnWidths = columnWidths;
  if (hiddenColumns.length) options.hiddenColumns = hiddenColumns;
  if (Object.keys(columnOutlineLevels).length) options.columnOutlineLevels = columnOutlineLevels;
  if (Object.keys(rowHeights).length) options.rowHeights = rowHeights;
  if (hiddenRows.length) options.hiddenRows = hiddenRows;
  if (Object.keys(rowOutlineLevels).length) options.rowOutlineLevels = rowOutlineLevels;
  if (worksheet['!autofilter']?.ref) options.autoFilter = { range: worksheet['!autofilter'].ref };
  if (worksheet['!margins'])
    options.pageSetup = pageSetup({ margins: { ...worksheet['!margins'] } });
  return options;
};

const sheetData = (worksheet: WorkSheet, name: string, hidden: number | undefined): ExcelData => {
  const data: CellValue[][] = [];
  const styles: Record<string, CellStyle> = {};
  const hyperlinks: Hyperlink[] = [];
  if (worksheet['!ref']) {
    const range = safe_decode_range(worksheet['!ref']);
    for (let row = range.s.r; row <= range.e.r; row++) {
      for (let column = range.s.c; column <= range.e.c; column++) {
        const address = encode_cell({ r: row, c: column });
        const cell = Object.prototype.hasOwnProperty.call(worksheet, address)
          ? (worksheet[address] as CellObject | undefined)
          : undefined;
        if (!cell || typeof cell !== 'object') continue;
        const value = cellValue(cell);
        const numberFormat = numberFormatOf(cell);
        const link = hyperlinkOf(cell, address);
        if (value === null && !numberFormat && !link) continue;
        (data[row] ??= [])[column] = value;
        if (numberFormat) styles[`${row}-${column}`] = { numberFormat };
        if (link) hyperlinks.push(link);
      }
    }
  }
  const mergeCells = (worksheet['!merges'] ?? [])
    .filter(merge => merge.s.r !== merge.e.r || merge.s.c !== merge.e.c)
    .map(merge => encode_range(merge));
  const options: SheetOptions = { name, ...layoutOf(worksheet) };
  if (hidden === 1) options.state = 'hidden';
  if (hidden === 2) options.state = 'veryHidden';
  return {
    data: Array.from(data, row => row ?? []),
    ...(Object.keys(styles).length ? { styles } : {}),
    ...(mergeCells.length ? { mergeCells } : {}),
    ...(hyperlinks.length ? { hyperlinks } : {}),
    options,
  };
};

const namesOf = (workbook: WorkBook): DefinedNameInput[] =>
  (workbook.Workbook?.Names ?? [])
    .filter(entry => entry && typeof entry.Name === 'string' && !entry.Name.startsWith('_xlnm.'))
    .map(entry => ({
      name: entry.Name,
      refersTo: entry.Ref,
      ...(typeof entry.Sheet === 'number' && workbook.SheetNames[entry.Sheet] !== undefined
        ? { sheet: workbook.SheetNames[entry.Sheet] }
        : {}),
      ...(entry.Hidden ? { hidden: true } : {}),
    }));

export interface SheetJsWriterInput {
  sheets: ExcelData[];
  options: ExcelWriterOptions;
}

export function sheetJsToExcelData(
  workbook: WorkBook,
  writing: Pick<WritingOptions, 'Props' | 'bookSST'> = {}
): SheetJsWriterInput {
  if (!workbook || !Array.isArray(workbook.SheetNames) || workbook.SheetNames.length === 0) {
    throw invalidInput('Workbook is empty');
  }
  const sheets = workbook.SheetNames.map((name, index) => {
    const worksheet = workbook.Sheets?.[name];
    if (!worksheet || typeof worksheet !== 'object') {
      throw invalidInput(`Cannot find sheet "${name}" in Sheets`);
    }
    return sheetData(worksheet, name, workbook.Workbook?.Sheets?.[index]?.Hidden);
  });
  const properties = { ...workbook.Props, ...writing.Props };
  const names = namesOf(workbook);
  const options: ExcelWriterOptions = {
    ...(properties.Author ? { creator: properties.Author } : {}),
    ...(properties.Title ? { title: properties.Title } : {}),
    ...(properties.Subject ? { subject: properties.Subject } : {}),
    ...(writing.bookSST ? { sharedStrings: true } : {}),
    ...(names.length ? { definedNames: definedNames(names) } : {}),
  };
  return { sheets, options };
}
