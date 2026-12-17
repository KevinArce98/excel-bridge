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
