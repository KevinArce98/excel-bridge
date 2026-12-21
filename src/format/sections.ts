export type Token =
  | { kind: 'literal'; text: string }
  | { kind: 'digit'; char: '0' | '#' | '?' }
  | { kind: 'point' }
  | { kind: 'comma' }
  | { kind: 'percent' }
  | { kind: 'exponent'; showPlus: boolean }
  | { kind: 'slash' }
  | { kind: 'denominator'; text: string }
  | { kind: 'text' }
  | { kind: 'general' }
  | { kind: 'date'; char: string; length: number }
  | { kind: 'elapsed'; unit: 'h' | 'm' | 's'; length: number }
  | { kind: 'subsecond'; digits: number }
  | { kind: 'meridiem'; am: string; pm: string };

export interface Condition {
  operator: string;
  operand: number;
}

export interface Section {
  tokens: Token[];
  isDate: boolean;
  hasText: boolean;
  condition?: Condition;
}

const DATE_CHARS = 'ymdhseb';
const CONDITION = /^\[(=|>=|<=|<>|>|<)\s*(-?\d+(?:\.\d*)?)\]$/;
const ELAPSED = /^\[(h+|m+|s+)\]$/i;
const LOCALE_PREFIX = /^\[\$([^-\]]*)/;

export const splitSections = (format: string): string[] => {
  const sections: string[] = [];
  let start = 0;
  let quoted = false;
  for (let index = 0; index < format.length; index++) {
    const char = format[index];
    if (char === '"') quoted = !quoted;
    else if (quoted) continue;
    else if (char === '\\' || char === '_' || char === '*') index++;
    else if (char === ';') {
      sections.push(format.slice(start, index));
      start = index + 1;
    }
  }
  sections.push(format.slice(start));
  return sections;
};

const isGeneralAt = (format: string, index: number): boolean =>
  format.slice(index, index + 7).toLowerCase() === 'general';

const bracketToken = (block: string, section: Section): Token | undefined => {
  const condition = CONDITION.exec(block);
  if (condition) {
    section.condition = { operator: condition[1], operand: Number(condition[2]) };
    return undefined;
  }
  const elapsed = ELAPSED.exec(block);
  if (elapsed) {
    section.isDate = true;
    const unit = elapsed[1][0].toLowerCase() as 'h' | 'm' | 's';
    return { kind: 'elapsed', unit, length: elapsed[1].length };
  }
  const prefix = LOCALE_PREFIX.exec(block);
  return prefix?.[1] ? { kind: 'literal', text: prefix[1] } : undefined;
};

export const parseSection = (format: string): Section => {
  const section: Section = { tokens: [], isDate: false, hasText: false };
  const tokens = section.tokens;
  const push = (token: Token | undefined) => token && tokens.push(token);
  let index = 0;
  let afterNumber = false;

  while (index < format.length) {
    const char = format[index];
    const lower = char.toLowerCase();
    const wasAfterNumber: boolean = afterNumber;
    afterNumber = false;

    if (char === '"') {
      const end = format.indexOf('"', index + 1);
      const close = end < 0 ? format.length : end;
      push({ kind: 'literal', text: format.slice(index + 1, close) });
      index = close + 1;
    } else if (char === '\\') {
      push({ kind: 'literal', text: format[index + 1] ?? '' });
      index += 2;
    } else if (char === '_') {
      push({ kind: 'literal', text: ' ' });
      index += 2;
    } else if (char === '*') {
      index += 2;
    } else if (char === '[') {
      const end = format.indexOf(']', index);
      const close = end < 0 ? format.length : end;
      push(bracketToken(format.slice(index, close + 1), section));
      index = close + 1;
    } else if (char === '@') {
      section.hasText = true;
      push({ kind: 'text' });
      index++;
    } else if (lower === 'g' && isGeneralAt(format, index)) {
      push({ kind: 'general' });
      index += 7;
    } else if (char === '0' || char === '#' || char === '?') {
      push({ kind: 'digit', char });
      afterNumber = true;
      index++;
    } else if (char === '.') {
      const digits = /^0+/.exec(format.slice(index + 1))?.[0].length ?? 0;
      if (section.isDate && digits > 0) {
        push({ kind: 'subsecond', digits });
        index += digits + 1;
      } else {
        push({ kind: 'point' });
        afterNumber = true;
        index++;
      }
    } else if (char === ',') {
      push({ kind: 'comma' });
      afterNumber = wasAfterNumber;
      index++;
    } else if (char === '%') {
      push({ kind: 'percent' });
      afterNumber = wasAfterNumber;
      index++;
    } else if (lower === 'e' && wasAfterNumber && /^[eE][+-][0#?]/.test(format.slice(index))) {
      push({ kind: 'exponent', showPlus: format[index + 1] === '+' });
      afterNumber = true;
      index += 2;
    } else if (char === '/' && wasAfterNumber) {
      push({ kind: 'slash' });
      const fixed = /^\d+/.exec(format.slice(index + 1))?.[0];
      if (fixed && !fixed.startsWith('0')) {
        push({ kind: 'denominator', text: fixed });
        index += fixed.length + 1;
      } else {
        afterNumber = true;
        index++;
      }
    } else if (format.slice(index, index + 5).toUpperCase() === 'AM/PM') {
      section.isDate = true;
      push({
        kind: 'meridiem',
        am: format.slice(index, index + 2),
        pm: format.slice(index + 3, index + 5),
      });
      index += 5;
    } else if (format.slice(index, index + 3).toUpperCase() === 'A/P') {
      section.isDate = true;
      push({ kind: 'meridiem', am: char, pm: format[index + 2] });
      index += 3;
    } else if (lower === 'b' && (format[index + 1] === '1' || format[index + 1] === '2')) {
      index += 2;
    } else if (DATE_CHARS.includes(lower) || lower === 'g') {
      let length = 1;
      while (format[index + length]?.toLowerCase() === lower) length++;
      section.isDate = true;
      push({ kind: 'date', char: lower, length });
      index += length;
    } else {
      push({ kind: 'literal', text: char });
      index++;
    }
  }
  return section;
};
