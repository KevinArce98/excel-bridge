import { formatCellValue, isDateNumberFormat, resolveNumberFormat } from '../format';
import type { CellObject, NumberFormat } from './types';

const MS_PER_DAY = 86_400_000;
const EPOCH_1900 = Date.UTC(1899, 11, 30);
const DAYS_BETWEEN_DATE_SYSTEMS = 1462;
export const DEFAULT_DATE_FORMAT = 'm/d/yy';

export const ERROR_TEXT: Readonly<Record<number, string>> = {
  0: '#NULL!',
  7: '#DIV/0!',
  15: '#VALUE!',
  23: '#REF!',
  29: '#NAME?',
  36: '#NUM!',
  42: '#N/A',
  43: '#GETTING_DATA',
  255: '#WTF?',
};

export const ERROR_CODE: Readonly<Record<string, number>> = Object.fromEntries(
  Object.entries(ERROR_TEXT).map(([code, text]) => [text, Number(code)])
);

export const datenum = (date: Date, date1904 = false): number => {
  const serial = (date.getTime() - EPOCH_1900) / MS_PER_DAY;
  if (date1904) {
    const shifted = serial - DAYS_BETWEEN_DATE_SYSTEMS;
    return shifted < -1402 ? shifted - 1 : shifted;
  }
  return serial < 60 ? serial - 1 : serial;
};

export const numdate = (serial: number): Date | number => {
  if (serial >= 60 && serial < 61) return serial;
  return new Date((serial > 60 ? serial : serial + 1) * MS_PER_DAY + EPOCH_1900);
};

export const localToUtc = (date: Date): Date =>
  new Date(
    Date.UTC(
      date.getFullYear(),
      date.getMonth(),
      date.getDate(),
      date.getHours(),
      date.getMinutes(),
      date.getSeconds(),
      date.getMilliseconds()
    )
  );

export const utcToLocal = (date: Date): Date =>
  new Date(
    date.getUTCFullYear(),
    date.getUTCMonth(),
    date.getUTCDate(),
    date.getUTCHours(),
    date.getUTCMinutes(),
    date.getUTCSeconds(),
    date.getUTCMilliseconds()
  );

export interface SsfOptions {
  date1904?: boolean;
  dateNF?: NumberFormat;
}

export const ssfFormat = (
  format: NumberFormat,
  value: unknown,
  { date1904 = false, dateNF }: SsfOptions = {}
): string => {
  const isDefaultDate = format === 14 || format === DEFAULT_DATE_FORMAT;
  let resolved: NumberFormat = isDefaultDate && dateNF !== undefined ? dateNF : format;
  let shown = value;
  if (value instanceof Date) {
    shown = datenum(value, date1904);
    if (resolveNumberFormat(resolved).slice(0, 7).toLowerCase() === 'general') {
      resolved = dateNF ?? DEFAULT_DATE_FORMAT;
    }
  }
  if (typeof shown !== 'number' && typeof shown !== 'string' && typeof shown !== 'boolean') {
    return '';
  }
  return formatCellValue(shown, resolved, { date1904 });
};

export const isDateFormat = (format: NumberFormat | undefined): boolean =>
  format !== undefined && isDateNumberFormat(resolveNumberFormat(format));

export const format_cell = (
  cell: CellObject | null | undefined,
  value?: unknown,
  options?: { dateNF?: NumberFormat }
): string => {
  if (cell === null || cell === undefined || cell.t === undefined || cell.t === 'z') return '';
  if (cell.w !== undefined) return cell.w;
  if (cell.t === 'd' && cell.z === undefined && options?.dateNF !== undefined)
    cell.z = options.dateNF;
  const raw = value === undefined || value === null ? cell.v : value;
  if (cell.t === 'e') return ERROR_TEXT[raw as number] ?? String(raw);
  const shown = cell.t === 'd' && raw instanceof Date ? datenum(raw) : raw;
  const format = cell.z ?? (cell.t === 'd' && raw instanceof Date ? 14 : 0);
  cell.w = ssfFormat(format, shown);
  return cell.w;
};
