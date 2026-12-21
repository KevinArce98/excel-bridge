import { generalNumber } from './general';
import type { Token } from './sections';

type DigitToken = Extract<Token, { kind: 'digit' }>;

interface Rounded {
  integer: string;
  fraction: string;
}

const MAX_FRACTION_DIGITS = 7;
const SIGNIFICANT_DIGITS = 15;

const expandExponent = (text: string): string => {
  const match = /^(\d)(?:\.(\d+))?e([+-]\d+)$/.exec(text);
  if (!match) return text;
  const digits = match[1] + (match[2] ?? '');
  const exponent = Number(match[3]);
  if (exponent < 0) return `0.${'0'.repeat(-exponent - 1)}${digits}`;
  return digits.length > exponent + 1
    ? `${digits.slice(0, exponent + 1)}.${digits.slice(exponent + 1)}`
    : digits.padEnd(exponent + 1, '0');
};

export const roundDecimal = (magnitude: number, decimals: number): Rounded => {
  const [whole, fraction = ''] = expandExponent(magnitude.toPrecision(SIGNIFICANT_DIGITS)).split(
    '.'
  );
  const padded = fraction.padEnd(decimals + 1, '0');
  const kept = whole + padded.slice(0, decimals);
  const digits =
    padded[decimals] >= '5' ? (BigInt(kept) + 1n).toString().padStart(kept.length, '0') : kept;
  const integer = digits.slice(0, digits.length - decimals).replace(/^0+/, '');
  return { integer, fraction: digits.slice(digits.length - decimals) };
};

const placeholderFill = (token: DigitToken): string =>
  token.char === '0' ? '0' : token.char === '?' ? ' ' : '';

const fillRightToLeft = (
  out: string[],
  tokens: Token[],
  indexes: number[],
  digits: string
): void => {
  let remaining = digits;
  for (let position = indexes.length - 1; position >= 0; position--) {
    const index = indexes[position];
    out[index] = remaining ? remaining.slice(-1) : placeholderFill(tokens[index] as DigitToken);
    remaining = remaining.slice(0, -1);
  }
  if (remaining && indexes.length > 0) out[indexes[0]] = remaining + out[indexes[0]];
};

const fillLeftToRight = (
  out: string[],
  tokens: Token[],
  indexes: number[],
  digits: string
): void => {
  const significant = digits.replace(/0+$/, '').length;
  indexes.forEach((index, position) => {
    const token = tokens[index] as DigitToken;
    out[index] =
      token.char === '0' || position < significant ? digits[position] : placeholderFill(token);
  });
};

const fillGrouped = (out: string[], tokens: Token[], indexes: number[], digits: string): void => {
  const firstZero = indexes.findIndex(index => (tokens[index] as DigitToken).char === '0');
  const minimum = firstZero < 0 ? 0 : indexes.length - firstZero;
  const grouped = digits.padStart(minimum, '0').replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  indexes.forEach((index, position) => {
    out[index] = position === 0 ? grouped : '';
  });
};

const digitIndexes = (tokens: Token[], from: number, to: number): number[] => {
  const indexes: number[] = [];
  for (let index = from; index < to; index++)
    if (tokens[index].kind === 'digit') indexes.push(index);
  return indexes;
};

const bestFraction = (value: number, maxDenominator: number): [number, number] => {
  let rest = value;
  let [p2, p1, p] = [0, 1, 0];
  let [q2, q1, q] = [1, 0, 0];
  while (q1 < maxDenominator) {
    const whole = Math.floor(rest);
    p = whole * p1 + p2;
    q = whole * q1 + q2;
    if (rest - whole < 5e-8) break;
    rest = 1 / (rest - whole);
    [p2, p1] = [p1, p];
    [q2, q1] = [q1, q];
  }
  if (q > maxDenominator) [p, q] = q1 > maxDenominator ? [p2, q2] : [p1, q1];
  return [p, q];
};

interface Layout {
  out: string[];
  thousands: boolean;
  scale: number;
}

const layoutCommas = (tokens: Token[], integerEnd: number): Layout => {
  const out: string[] = tokens.map(token => (token.kind === 'percent' ? '%' : ''));
  let thousands = false;
  let scale = 0;
  let seenDigit = false;
  tokens.forEach((token, index) => {
    if (token.kind === 'digit') seenDigit = true;
    if (token.kind !== 'comma') return;
    if (!seenDigit) out[index] = ',';
    else if (index < integerEnd && tokens[index + 1]?.kind === 'digit') thousands = true;
    else scale++;
  });
  return { out, thousands, scale };
};

const formatFraction = (tokens: Token[], out: string[], magnitude: number, slash: number): void => {
  const numerator: number[] = [];
  for (let index = slash - 1; index >= 0 && tokens[index].kind === 'digit'; index--)
    numerator.unshift(index);
  const integer = digitIndexes(tokens, 0, numerator[0] ?? slash);
  const fixed = tokens[slash + 1];
  let denominatorEnd = fixed?.kind === 'denominator' ? slash + 2 : slash + 1;
  while (tokens[denominatorEnd]?.kind === 'digit') denominatorEnd++;
  const denominator = digitIndexes(tokens, slash + 1, denominatorEnd);
  const mixed = integer.length > 0;

  let whole = 0;
  let top: number;
  let bottom: number;
  if (fixed?.kind === 'denominator') {
    bottom = Number(fixed.text);
    top = Math.round(magnitude * bottom);
  } else {
    const limit = 10 ** Math.min(Math.max(denominator.length, 1), MAX_FRACTION_DIGITS) - 1;
    [top, bottom] = bestFraction(magnitude, limit);
  }
  if (mixed) {
    whole = Math.floor(top / bottom);
    top -= whole * bottom;
  }

  out[slash] = '/';
  if (fixed?.kind === 'denominator') out[slash + 1] = fixed.text;
  if (mixed && top === 0) {
    fillRightToLeft(out, tokens, integer, String(whole));
    for (let index = numerator[0] ?? slash; index < denominatorEnd; index++) {
      out[index] = ' '.repeat(out[index].length || 1);
    }
    return;
  }
  fillRightToLeft(out, tokens, integer, whole ? String(whole) : '');
  fillRightToLeft(out, tokens, numerator, String(top));
  const text = String(bottom);
  denominator.forEach((index, position) => {
    out[index] = text[position] ?? placeholderFill(tokens[index] as DigitToken);
  });
};

const formatScientific = (
  tokens: Token[],
  out: string[],
  magnitude: number,
  exponentAt: number
): void => {
  const exponentToken = tokens[exponentAt] as Extract<Token, { kind: 'exponent' }>;
  const pointAt = tokens.findIndex((token, index) => token.kind === 'point' && index < exponentAt);
  const integer = digitIndexes(tokens, 0, pointAt < 0 ? exponentAt : pointAt);
  const decimals = pointAt < 0 ? [] : digitIndexes(tokens, pointAt + 1, exponentAt);
  const exponentDigits = digitIndexes(tokens, exponentAt + 1, tokens.length);
  const engineering =
    integer.length > 1 && integer.some(index => (tokens[index] as DigitToken).char === '#');

  const [mantissaText, powerText] = magnitude.toExponential(SIGNIFICANT_DIGITS - 1).split('e');
  const power = Number(powerText);
  const exponentFor = (decimalPower: number): number =>
    engineering
      ? Math.floor(decimalPower / integer.length) * integer.length
      : decimalPower - integer.length + 1;
  let exponent = magnitude === 0 ? 0 : exponentFor(power);
  let rounded = roundDecimal(Number(`${mantissaText}e${power - exponent}`), decimals.length);
  if (magnitude !== 0 && rounded.integer.length > integer.length) {
    exponent = exponentFor(power + 1);
    rounded = roundDecimal(Number(`${mantissaText}e${power - exponent}`), decimals.length);
  }

  fillRightToLeft(out, tokens, integer, rounded.integer);
  if (integer.length === 0 && rounded.integer) out[pointAt] = rounded.integer;
  if (pointAt >= 0) out[pointAt] += '.';
  fillLeftToRight(out, tokens, decimals, rounded.fraction);
  out[exponentAt] = `E${exponent < 0 ? '-' : exponentToken.showPlus ? '+' : ''}`;
  fillRightToLeft(out, tokens, exponentDigits, String(Math.abs(exponent)).replace(/^0$/, ''));
};

const formatDecimal = (tokens: Token[], layout: Layout, magnitude: number): void => {
  const { out } = layout;
  const pointAt = tokens.findIndex(token => token.kind === 'point');
  const integer = digitIndexes(tokens, 0, pointAt < 0 ? tokens.length : pointAt);
  const decimals = pointAt < 0 ? [] : digitIndexes(tokens, pointAt + 1, tokens.length);
  const rounded = roundDecimal(magnitude, decimals.length);
  if (layout.thousands) fillGrouped(out, tokens, integer, rounded.integer);
  else fillRightToLeft(out, tokens, integer, rounded.integer);
  if (pointAt >= 0) out[pointAt] = (integer.length === 0 ? rounded.integer : '') + '.';
  fillLeftToRight(out, tokens, decimals, rounded.fraction);
};

export const formatNumberSection = (tokens: Token[], value: number, signed: boolean): string => {
  const slash = tokens.findIndex(token => token.kind === 'slash');
  const exponentAt = tokens.findIndex(token => token.kind === 'exponent');
  const pointAt = tokens.findIndex(token => token.kind === 'point');
  const integerEnd = [slash, exponentAt, pointAt]
    .filter(index => index >= 0)
    .reduce((a, b) => Math.min(a, b), tokens.length);
  const layout = layoutCommas(tokens, integerEnd);
  const percents = tokens.filter(token => token.kind === 'percent').length;
  const magnitude = (Math.abs(value) * 100 ** percents) / 1000 ** layout.scale;
  const hasDigits = tokens.some(token => token.kind === 'digit');

  if (hasDigits) {
    if (slash >= 0) formatFraction(tokens, layout.out, magnitude, slash);
    else if (exponentAt >= 0) formatScientific(tokens, layout.out, magnitude, exponentAt);
    else formatDecimal(tokens, layout, magnitude);
  }

  const text = tokens
    .map((token, index) => {
      switch (token.kind) {
        case 'literal':
          return token.text;
        case 'general':
        case 'text':
          return generalNumber(signed ? value : Math.abs(value));
        case 'point':
          return hasDigits ? layout.out[index] : '.';
        default:
          return layout.out[index];
      }
    })
    .join('');
  return signed && value < 0 && hasDigits ? `-${text}` : text;
};
