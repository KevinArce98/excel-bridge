import { dateToExcelSerial } from '../core/date-utils';
import { BUILT_IN_NUMBER_FORMATS } from '../core/number-formats';
import { formatDateSection } from './date';
import { generalNumber } from './general';
import { formatNumberSection } from './number';
import { parseSection, splitSections } from './sections';
import type { Condition, Section } from './sections';

export type FormattableValue = number | string | boolean | Date | null | undefined;

export interface FormatCellValueOptions {
  date1904?: boolean;
}

const GENERAL = 'General';
const DEFAULT_DATE_FORMAT = 'm/d/yy';
const DAYS_BETWEEN_DATE_SYSTEMS = 1462;

const FORMAT_ALIASES: Readonly<Record<number, number>> = {
  5: 37,
  6: 38,
  7: 39,
  8: 40,
  23: 0,
  24: 0,
  25: 0,
  26: 0,
  27: 14,
  28: 14,
  29: 14,
  30: 14,
  31: 14,
  50: 14,
  51: 14,
  52: 14,
  53: 14,
  54: 14,
  55: 14,
  57: 14,
  58: 14,
  59: 1,
  60: 2,
  61: 3,
  62: 4,
  67: 9,
  68: 10,
  69: 12,
  70: 13,
  71: 14,
  72: 14,
  73: 15,
  74: 16,
  75: 17,
  76: 20,
  77: 21,
  78: 22,
  79: 45,
  80: 46,
  81: 47,
  82: 0,
};

const IMPLIED_FORMATS: Readonly<Record<number, string>> = {
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  56: '"上午/下午 "hh"時"mm"分"ss"秒 "',
  63: '"$"#,##0_);\\("$"#,##0\\)',
  64: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  65: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  66: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
};

const builtInFormat = (id: number): string | undefined =>
  id === 0 ? GENERAL : id === 14 ? DEFAULT_DATE_FORMAT : BUILT_IN_NUMBER_FORMATS[id];

export const resolveNumberFormat = (format: string | number | null | undefined): string => {
  if (typeof format === 'string') return format || GENERAL;
  if (typeof format !== 'number') return GENERAL;
  const alias = FORMAT_ALIASES[format];
  return (
    builtInFormat(format) ??
    (alias === undefined ? undefined : builtInFormat(alias)) ??
    IMPLIED_FORMATS[format] ??
    GENERAL
  );
};

const MAX_CACHED_FORMATS = 512;
const parsedFormats = new Map<string, Section[]>();

const sectionsOf = (format: string): Section[] => {
  let sections = parsedFormats.get(format);
  if (!sections) {
    if (parsedFormats.size >= MAX_CACHED_FORMATS) parsedFormats.clear();
    sections = splitSections(format).slice(0, 4).map(parseSection);
    parsedFormats.set(format, sections);
  }
  return sections;
};

const isGeneral = (format: string): boolean => format.slice(0, 7).toLowerCase() === 'general';

const meets = (value: number, condition: Condition | undefined): boolean => {
  if (!condition) return false;
  const { operator, operand } = condition;
  switch (operator) {
    case '=':
      return value === operand;
    case '>':
      return value > operand;
    case '<':
      return value < operand;
    case '<>':
      return value !== operand;
    case '>=':
      return value >= operand;
    default:
      return value <= operand;
  }
};

const textOf = (section: Section, text: string): string =>
  section.tokens
    .map(token => (token.kind === 'literal' ? token.text : token.kind === 'text' ? text : ''))
    .join('');

const formatText = (sections: Section[], text: string): string => {
  const last = sections[sections.length - 1];
  return sections.length === 4 || last.hasText ? textOf(last, text) : text;
};

const formatNumber = (sections: Section[], value: number, date1904: boolean): string => {
  if (Number.isNaN(value)) return '#NUM!';
  if (!Number.isFinite(value)) return '#DIV/0!';
  const textLast = sections.length < 4 && sections[sections.length - 1].hasText;
  const count = sections.length - (textLast ? 1 : 0);
  const [first, second = first, third] = sections;
  const general: Section = { tokens: [{ kind: 'general' }], isDate: false, hasText: false };
  const [positive, negative, zero] =
    count === 0
      ? [general, general, general]
      : [first, count > 1 ? second : first, count > 2 ? third : first];

  let chosen = value > 0 ? positive : value < 0 ? negative : zero;
  if (positive.condition || negative.condition) {
    chosen = meets(value, positive.condition)
      ? positive
      : meets(value, negative.condition)
        ? negative
        : positive.condition && negative.condition
          ? zero
          : negative;
  }
  const signed = count <= 1;
  const shown = signed ? value : Math.abs(value);
  if (!chosen.isDate) return formatNumberSection(chosen.tokens, shown, signed);
  return shown < 0 ? '' : formatDateSection(chosen.tokens, shown, date1904);
};

export function formatCellValue(
  value: FormattableValue,
  numberFormat?: string | number,
  options: FormatCellValueOptions = {}
): string {
  if (value === null || value === undefined || value === '') return '';
  const date1904 = options.date1904 === true;
  let format = resolveNumberFormat(numberFormat);
  let shown: number | string | boolean = value as number | string | boolean;
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return '';
    shown = dateToExcelSerial(value) - (date1904 ? DAYS_BETWEEN_DATE_SYSTEMS : 0);
    if (isGeneral(format)) format = DEFAULT_DATE_FORMAT;
  }
  if (isGeneral(format)) {
    return typeof shown === 'number'
      ? generalNumber(shown)
      : typeof shown === 'boolean'
        ? String(shown).toUpperCase()
        : shown;
  }
  const sections = sectionsOf(format);
  if (typeof shown === 'number') return formatNumber(sections, shown, date1904);
  return formatText(sections, typeof shown === 'boolean' ? String(shown).toUpperCase() : shown);
}

export const isDateNumberFormat = (format: string | number): boolean => {
  const resolved = resolveNumberFormat(format);
  return !isGeneral(resolved) && sectionsOf(resolved).some(section => section.isDate);
};
