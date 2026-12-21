import { toBytes } from '../core/package-paths';

export type SpreadsheetFormat = 'xlsx' | 'xls' | 'unknown';

const ZIP_SIGNATURE = [0x50, 0x4b, 0x03, 0x04];

export const COMPOUND_FILE_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export const startsWithSignature = (bytes: Uint8Array, signature: number[]): boolean =>
  signature.every((byte, index) => bytes[index] === byte);

export const detectSpreadsheetFormat = (input: Uint8Array | ArrayBuffer): SpreadsheetFormat => {
  const bytes = toBytes(input, 'file');
  if (startsWithSignature(bytes, ZIP_SIGNATURE)) return 'xlsx';
  return startsWithSignature(bytes, COMPOUND_FILE_SIGNATURE) ? 'xls' : 'unknown';
};
