import { invalidInput } from './errors';

export const NUMBER_FORMATS = {
  integer: '0',
  decimal: '0.00',
  thousands: '#,##0',
  thousandsDecimal: '#,##0.00',
  percent: '0%',
  percentDecimal: '0.00%',
  scientific: '0.00E+00',
  date: 'yyyy-mm-dd',
  dateTime: 'yyyy-mm-dd hh:mm',
  time: 'hh:mm:ss',
  duration: '[h]:mm:ss',
  text: '@',
} as const;

export const BUILT_IN_NUMBER_FORMATS: Readonly<Record<number, string>> = {
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

export interface CurrencyFormatOptions {
  decimals?: number;
  symbolAfter?: boolean;
  negativeInParentheses?: boolean;
}

export const currencyFormat = (
  symbol: string,
  { decimals = 2, symbolAfter = false, negativeInParentheses = false }: CurrencyFormatOptions = {}
): string => {
  if (!Number.isInteger(decimals) || decimals < 0 || decimals > 10) {
    throw invalidInput(`Currency decimals ${decimals} must be a whole number from 0 to 10`);
  }
  const quoted = `"${symbol.replace(/"/g, '')}"`;
  const amount = decimals > 0 ? `#,##0.${'0'.repeat(decimals)}` : '#,##0';
  const positive = symbolAfter ? `${amount} ${quoted}` : `${quoted}${amount}`;
  const negative = negativeInParentheses ? `(${positive})` : `-${positive}`;
  return `${positive};${negative}`;
};
