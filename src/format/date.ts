import { generalNumber } from './general';
import type { Token } from './sections';

const MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];
const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const SECONDS_PER_DAY = 86_400;
const LAST_SERIAL = 2_958_465;
const LEAP_BUG_SERIAL = 60;
const DAYS_BETWEEN_DATE_SYSTEMS = 1462;

export interface DateParts {
  year: number;
  month: number;
  day: number;
  weekday: number;
  hours: number;
  minutes: number;
  seconds: number;
  fraction: number;
  elapsedDays: number;
}

const LITERAL_MARKS: Partial<Record<Token['kind'], string>> = {
  point: '.',
  comma: ',',
  percent: '%',
  slash: '/',
};

const pad = (value: number, length: number): string => String(value).padStart(length, '0');

const normalizedSerial = (serial: number): number => {
  const text = serial.toPrecision(16);
  const mantissaEnd = text.includes('e') ? text.indexOf('e') : text.length;
  const mantissa = text.slice(0, mantissaEnd);
  const kept = mantissa.includes('.')
    ? mantissa.slice(0, mantissa.startsWith('0.') ? 17 : 16)
    : mantissa.slice(0, 15).padEnd(mantissa.length, '0');
  return Number(kept + text.slice(mantissaEnd));
};

const calendarOf = (serialDay: number): Pick<DateParts, 'year' | 'month' | 'day' | 'weekday'> => {
  if (serialDay === LEAP_BUG_SERIAL) return { year: 1900, month: 2, day: 29, weekday: 3 };
  if (serialDay === 0) return { year: 1900, month: 1, day: 0, weekday: 6 };
  const shifted = serialDay > LEAP_BUG_SERIAL ? serialDay - 1 : serialDay;
  const date = new Date(Date.UTC(1900, 0, shifted));
  const weekday = date.getUTCDay();
  return {
    year: date.getUTCFullYear(),
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
    weekday: shifted < LEAP_BUG_SERIAL ? (weekday + 6) % 7 : weekday,
  };
};

export const dateParts = (
  serial: number,
  date1904: boolean,
  roundToDigits: number | undefined
): DateParts | undefined => {
  if (!(serial >= 0 && serial <= LAST_SERIAL)) return undefined;
  const value = normalizedSerial(serial);
  let elapsedDays = Math.floor(value);
  const daySeconds = SECONDS_PER_DAY * (value - elapsedDays);
  let wholeSeconds = Math.floor(daySeconds);
  let fraction = daySeconds - wholeSeconds;
  if (Math.abs(fraction) < 1e-6) fraction = 0;
  if (fraction > 0.9999) {
    fraction = 0;
    wholeSeconds++;
  }
  if (roundToDigits !== undefined) {
    const scale = 10 ** roundToDigits;
    fraction =
      roundToDigits === 0 ? (fraction >= 0.5 ? 1 : 0) : Math.round(fraction * scale) / scale;
    if (fraction >= 1) {
      fraction = 0;
      wholeSeconds++;
    }
  }
  if (wholeSeconds >= SECONDS_PER_DAY) {
    wholeSeconds -= SECONDS_PER_DAY;
    elapsedDays++;
  }
  return {
    ...calendarOf(elapsedDays + (date1904 ? DAYS_BETWEEN_DATE_SYSTEMS : 0)),
    hours: Math.floor(wholeSeconds / 3600),
    minutes: Math.floor(wholeSeconds / 60) % 60,
    seconds: wholeSeconds % 60,
    fraction,
    elapsedDays,
  };
};

const isTimeToken = (token: Token): boolean =>
  token.kind === 'elapsed' ||
  token.kind === 'subsecond' ||
  (token.kind === 'date' && (token.char === 'h' || token.char === 's'));

const neighbour = (tokens: Token[], from: number, step: number): Token | undefined => {
  for (let index = from + step; index >= 0 && index < tokens.length; index += step) {
    const token = tokens[index];
    if (token.kind === 'date' || token.kind === 'elapsed') return token;
  }
  return undefined;
};

const unitOf = (token: Token | undefined): string | undefined =>
  token?.kind === 'date' ? token.char : token?.kind === 'elapsed' ? token.unit : undefined;

export const minuteTokens = (tokens: Token[]): Set<number> => {
  const minutes = new Set<number>();
  tokens.forEach((token, index) => {
    if (token.kind !== 'date' || token.char !== 'm' || token.length > 2) return;
    if (
      unitOf(neighbour(tokens, index, -1)) === 'h' ||
      unitOf(neighbour(tokens, index, 1)) === 's'
    ) {
      minutes.add(index);
    }
  });
  return minutes;
};

const yearText = (year: number, length: number): string =>
  length <= 2 ? pad(year % 100, 2) : pad(year % 10000, 4);

const monthText = (month: number, length: number): string => {
  const name = MONTHS[month - 1];
  if (length <= 2) return pad(month, length);
  if (length === 3) return name.slice(0, 3);
  return length === 5 ? name[0] : name;
};

export const formatDateSection = (tokens: Token[], serial: number, date1904: boolean): string => {
  const minutes = minuteTokens(tokens);
  const subsecondDigits = Math.min(
    3,
    tokens.reduce(
      (most, token) => (token.kind === 'subsecond' ? Math.max(most, token.digits) : most),
      0
    )
  );
  const hasTime = minutes.size > 0 || tokens.some(isTimeToken);
  const parts = dateParts(serial, date1904, hasTime ? subsecondDigits : undefined);
  if (!parts) return '';
  const twelveHour = tokens.some(token => token.kind === 'meridiem');
  const totalHours = parts.elapsedDays * 24 + parts.hours;
  const totalMinutes = totalHours * 60 + parts.minutes;

  return tokens
    .map((token, index): string => {
      switch (token.kind) {
        case 'literal':
          return token.text;
        case 'meridiem':
          return parts.hours >= 12 ? token.pm : token.am;
        case 'subsecond':
          return `.${parts.fraction.toFixed(subsecondDigits).slice(2, 2 + token.digits)}`;
        case 'elapsed': {
          const amount =
            token.unit === 'h'
              ? totalHours
              : token.unit === 'm'
                ? totalMinutes
                : totalMinutes * 60 + parts.seconds;
          return pad(amount, Math.min(token.length, 2));
        }
        case 'date':
          break;
        case 'general':
          return generalNumber(serial);
        case 'digit':
          return token.char;
        case 'denominator':
          return token.text;
        default:
          return LITERAL_MARKS[token.kind] ?? '';
      }
      const width = Math.min(token.length, 2);
      if (minutes.has(index)) return pad(parts.minutes, width);
      switch (token.char) {
        case 'y':
          return yearText(parts.year, token.length);
        case 'b':
          return yearText(parts.year + 543, token.length);
        case 'e':
          return String(parts.year);
        case 'm':
          return monthText(parts.month, token.length);
        case 'd':
          return token.length <= 2
            ? pad(parts.day, token.length)
            : WEEKDAYS[parts.weekday].slice(0, token.length === 3 ? 3 : undefined);
        case 'h':
          return pad(twelveHour ? ((parts.hours + 11) % 12) + 1 : parts.hours, width);
        case 's':
          return pad(parts.seconds, width);
        default:
          return '';
      }
    })
    .join('');
};
