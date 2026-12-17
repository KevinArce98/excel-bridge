import { invalidInput } from './errors';
import type { PageMargins } from './types';

export const PAPER_SIZES = {
  letter: 1,
  tabloid: 3,
  legal: 5,
  a3: 8,
  a4: 9,
  a5: 11,
} as const;

export const MAX_OUTLINE_LEVEL = 7;

export const DEFAULT_MARGINS: Required<PageMargins> = {
  left: 0.7,
  right: 0.7,
  top: 0.75,
  bottom: 0.75,
  header: 0.3,
  footer: 0.3,
};

export const checkNumber = (
  label: string,
  value: unknown,
  min: number,
  max: number,
  wholeNumber = true
): number => {
  const valid =
    typeof value === 'number' &&
    Number.isFinite(value) &&
    value >= min &&
    value <= max &&
    (!wholeNumber || Number.isInteger(value));
  if (!valid) {
    throw invalidInput(
      `${label} ${String(value)} must be ${wholeNumber ? 'a whole number' : 'a number'} from ${min} to ${max}`
    );
  }
  return value as number;
};

export const checkOutlineLevel = (label: string, level: unknown): number =>
  checkNumber(`${label} outline level`, level, 0, MAX_OUTLINE_LEVEL);

const highestLevel = (levels: Record<number, number> = {}): number =>
  Object.values(levels).reduce((highest, level) => Math.max(highest, level), 0);

export const generateSheetFormatPrXml = (
  rowOutlineLevels?: Record<number, number>,
  columnOutlineLevels?: Record<number, number>
): string => {
  const rowLevel = highestLevel(rowOutlineLevels);
  const columnLevel = highestLevel(columnOutlineLevels);
  if (!rowLevel && !columnLevel) return '';
  return `\n  <sheetFormatPr defaultRowHeight="15"${rowLevel ? ` outlineLevelRow="${rowLevel}"` : ''}${columnLevel ? ` outlineLevelCol="${columnLevel}"` : ''}/>`;
};
