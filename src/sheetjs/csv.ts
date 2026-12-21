import { encode_cell, encode_range } from './address';
import {
  DEFAULT_DATE_FORMAT,
  ERROR_CODE,
  datenum,
  localToUtc,
  ssfFormat,
  utcToLocal,
} from './cells';
import type { CellObject, ParsingOptions, Range, Table2SheetOpts, WorkSheet } from './types';

const SEPARATORS = [',', '\t', ';', '|'];
const SEPARATOR_WEIGHT: Readonly<Record<string, number>> = { ',': 3, '\t': 2, ';': 1, '|': 0 };
const TIME_12 =
  /^(0?\d|1[0-2])(?:|:([0-5]?\d)(?:|(\.\d+)(?:|:([0-5]?\d))|:([0-5]?\d)(|\.\d+)))\s+([ap])m?$/;
const TIME_24 =
  /^([01]?\d|2[0-3])(?:|:([0-5]?\d)(?:|(\.\d+)(?:|:([0-5]?\d))|:([0-5]?\d)(|\.\d+)))$/;
const ISO_LOCAL = /^(\d+)-(\d+)-(\d+)[T ](\d+):(\d+)(:\d+)(\.\d+)?[Z]?$/;
const DATE_TIME = /^(\d+)-(\d+)-(\d+)[T ](\d+):(\d+)(:\d+)?(\.\d+)?$/;
const MONTHS = [
  'january',
  'february',
  'march',
  'april',
  'may',
  'june',
  'july',
  'august',
  'september',
  'october',
  'november',
  'december',
];

const guessSeparator = (sample: string): string => {
  const counts = new Map<string, number>();
  let quoted = false;
  for (const character of sample) {
    if (character === '"') quoted = !quoted;
    else if (!quoted && SEPARATORS.includes(character)) {
      counts.set(character, (counts.get(character) ?? 0) + 1);
    }
  }
  if (counts.size === 0) return ',';
  return [...counts.entries()].sort(
    ([a, countA], [b, countB]) => countA - countB || SEPARATOR_WEIGHT[a] - SEPARATOR_WEIGHT[b]
  )[counts.size - 1][0];
};

export const fuzzyNumber = (text: string): number => {
  let value = Number(text);
  if (!Number.isNaN(value)) return Number.isFinite(value) ? value : NaN;
  if (!/\d/.test(text)) return value;
  let weight = 1;
  let cleaned = text
    .replace(/(\d),(\d)/g, '$1$2')
    .replace(/[$]/g, '')
    .replace(/[%]/g, () => {
      weight *= 100;
      return '';
    });
  value = Number(cleaned);
  if (!Number.isNaN(value)) return value / weight;
  cleaned = cleaned.replace(/[(]([^()]*)[)]/, (_, inner: string) => {
    weight = -weight;
    return inner;
  });
  value = Number(cleaned);
  return Number.isNaN(value) ? value : value / weight;
};

const timeOfDay = (hours: number, minutes: number, seconds: number, milliseconds: number): Date =>
  new Date(Date.UTC(1899, 11, 31, hours, minutes, seconds, milliseconds));

const parseTime = (match: RegExpMatchArray, twelveHour: boolean): Date => {
  const hourOf = (text: string) =>
    twelveHour ? (Number(text) % 12) + (match[7] === 'p' ? 12 : 0) : Number(text);
  const fraction = (text: string | undefined) => (text ? parseFloat(text) * 1000 : 0);
  if (!match[2]) return timeOfDay(hourOf(match[1]), 0, 0, 0);
  if (match[3]) {
    if (match[4]) return timeOfDay(hourOf(match[1]), +match[2], +match[4], fraction(match[3]));
    return timeOfDay(
      twelveHour && match[7] === 'p' ? 12 : 0,
      +match[1],
      +match[2],
      fraction(match[3])
    );
  }
  if (match[5]) return timeOfDay(hourOf(match[1]), +match[2], +match[5], fraction(match[6]));
  return timeOfDay(hourOf(match[1]), +match[2], 0, 0);
};

export const fuzzyDate = (text: string): Date => {
  if (ISO_LOCAL.test(text)) return text.includes('Z') ? new Date(text) : localToUtc(new Date(text));
  const lower = text.toLowerCase();
  const compact = lower.replace(/\s+/g, ' ').trim();
  let match = TIME_12.exec(compact);
  if (match) return parseTime(match, true);
  match = TIME_24.exec(compact);
  if (match) return parseTime(match, false);
  match = DATE_TIME.exec(compact);
  if (match) {
    return new Date(
      Date.UTC(
        +match[1],
        +match[2] - 1,
        +match[3],
        +match[4],
        +match[5],
        match[6] ? parseInt(match[6].slice(1), 10) : 0,
        match[7] ? parseInt(`${match[7]}0000`.slice(1, 4), 10) : 0
      )
    );
  }
  const invalid = new Date(NaN);
  const parsed = new Date(text.includes('UTC') ? text : `${text} UTC`);
  if (Number.isNaN(parsed.getDate())) return invalid;
  if (/jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec/.test(lower)) {
    const letters = lower.replace(/[^a-z]/g, '').replace(/([^a-z]|^)[ap]m?([^a-z]|$)/, '');
    if (letters.length > 3 && !MONTHS.includes(letters)) return invalid;
  } else if (/[a-z]/.test(lower.replace(/[ap]m?/, ''))) return invalid;
  const year = parsed.getFullYear() - 1900;
  if (year < 0 || year > 8099 || /[^-0-9:,/\\ ]/.test(text)) return invalid;
  return parsed;
};

const finishCell = (text: string, options: ParsingOptions): CellObject => {
  const cell: CellObject = { t: 's' };
  if (options.cellText !== false) cell.w = text;
  if (text.length === 0) return { ...cell, t: 'z' };
  if (options.raw || text.trim().length === 0) return { ...cell, t: 's', v: text };
  if (text[0] === '=') {
    if (text[1] === '"' && text[text.length - 1] === '"') {
      return { ...cell, t: 's', v: text.slice(2, -1).replace(/""/g, '"') };
    }
    return text.length > 1
      ? { ...cell, t: 's', f: text.slice(1), v: text }
      : { ...cell, t: 's', v: text };
  }
  if (text === 'TRUE') return { ...cell, t: 'b', v: true };
  if (text === 'FALSE') return { ...cell, t: 'b', v: false };
  const number = fuzzyNumber(text);
  if (!Number.isNaN(number)) return { ...cell, t: 'n', v: number };
  let date = fuzzyDate(text);
  if (!Number.isNaN(date.getDate())) {
    if (options.UTC === false) date = utcToLocal(date);
    else if (options.cellText !== false && options.dateNF) cell.w = ssfFormat(options.dateNF, date);
    const dated: CellObject = options.cellDates
      ? { ...cell, t: 'd', v: date }
      : { ...cell, t: 'n', v: datenum(date) };
    if (options.cellNF) dated.z = options.dateNF ?? DEFAULT_DATE_FORMAT;
    return dated;
  }
  if (text[0] === '#' && ERROR_CODE[text] !== undefined)
    return { ...cell, t: 'e', w: text, v: ERROR_CODE[text] };
  return { ...cell, t: 's', v: text };
};

export const typedTableCell = (text: string, options: Table2SheetOpts): CellObject => {
  if (text.length === 0) return { t: 'z', v: '' };
  if (options.raw || text.trim().length === 0) return { t: 's', v: text };
  if (text === 'TRUE' || text === 'FALSE') return { t: 'b', v: text === 'TRUE' };
  const number = fuzzyNumber(text);
  if (!Number.isNaN(number)) return { t: 'n', v: number };
  const date = fuzzyDate(text);
  if (!Number.isNaN(date.getDate())) {
    const z = options.dateNF ?? DEFAULT_DATE_FORMAT;
    return options.cellDates ? { t: 'd', v: date, z } : { t: 'n', v: datenum(date), z };
  }
  if (text[0] === '#' && ERROR_CODE[text] !== undefined)
    return { t: 'e', v: ERROR_CODE[text], w: text };
  return { t: 's', v: text };
};

export function csvToSheet(input: string, options: ParsingOptions = {}): WorkSheet {
  let text = input;
  let separator: string;
  if (text.startsWith('sep=') && (text[5] === '\r' || text[5] === '\n')) {
    separator = text[4];
    text = text.slice(text[5] === '\r' && text[6] === '\n' ? 7 : 6);
  } else separator = options.FS || guessSeparator(text.slice(0, 1024));

  const sheet: WorkSheet = {};
  const range: Range = { s: { c: 0, r: 0 }, e: { c: 0, r: 0 } };
  const rowLimit = options.sheetRows && options.sheetRows > 0 ? options.sheetRows : Infinity;
  let row = 0;
  let column = 0;
  let start = 0;
  let quoted = false;
  let startsQuoted = text[0] === '"';

  const finish = (end: number, terminator: string | undefined): boolean => {
    let field = text.slice(start, end);
    if (field.endsWith('\r')) field = field.slice(0, -1);
    if (field[0] === '"' && field[field.length - 1] === '"') {
      field = field.slice(1, -1).replace(/""/g, '"');
    }
    const cell = finishCell(field, options);
    if (cell.t !== 'z') sheet[encode_cell({ c: column, r: row })] = cell;
    start = end + 1;
    startsQuoted = text[start] === '"';
    range.e.c = Math.max(range.e.c, column);
    range.e.r = Math.max(range.e.r, row);
    if (terminator === separator) column++;
    else {
      column = 0;
      row++;
      if (row >= rowLimit) return true;
    }
    return false;
  };

  let end = 0;
  for (; end < text.length; end++) {
    const character = text[end];
    if (character === '"') {
      if (startsQuoted) quoted = !quoted;
    } else if (!quoted && (character === separator || character === '\n' || character === '\r')) {
      if (character === '\r' && text[end + 1] === '\n') end++;
      if (finish(end, character)) break;
    }
  }
  if (end - start > 0) finish(end, undefined);
  sheet['!ref'] = encode_range(range);
  return sheet;
}
