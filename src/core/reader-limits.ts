import { invalidInput } from './errors';
import type { ReaderLimitName } from './errors';
import type { ReadImagesPart } from '../reader/images';
import type { ReadNotesPart } from '../reader/notes';
import type { ReadProtectionPart } from '../reader/protection';
import type { ReadTablesPart } from '../reader/tables';

export interface ReaderLimitOptions {
  maxCells?: number;
  maxPartBytes?: number;
  maxTotalBytes?: number;
  maxSheets?: number;
}

export interface ExcelReaderOptions extends ReaderLimitOptions {
  images?: ReadImagesPart;
  notes?: ReadNotesPart;
  tables?: ReadTablesPart;
  protection?: ReadProtectionPart;
}

export const DEFAULT_READER_LIMITS: Required<ReaderLimitOptions> = {
  maxCells: 5_000_000,
  maxPartBytes: 268_435_456,
  maxTotalBytes: 536_870_912,
  maxSheets: 1_000,
};

export const resolveLimits = (
  options?: ReaderLimitOptions | null
): Required<ReaderLimitOptions> => {
  const limits = { ...DEFAULT_READER_LIMITS };
  (Object.keys(limits) as ReaderLimitName[]).forEach(name => {
    const value = options?.[name];
    if (value === undefined) return;
    if (!(typeof value === 'number' && value > 0)) {
      throw invalidInput(`${name} must be a number above 0, or Infinity`);
    }
    limits[name] = value;
  });
  return limits;
};
