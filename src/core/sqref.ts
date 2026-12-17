import { invalidInput } from './errors';
import { formatRange, parseRange } from './cell-ref';

export const normalizeSqref = (sqref: string): string => {
  const ranges = String(sqref).trim().split(/\s+/).filter(Boolean);
  if (ranges.length === 0) throw invalidInput(`Invalid range format: ${sqref}`);
  return ranges.map(range => formatRange(parseRange(range))).join(' ');
};
