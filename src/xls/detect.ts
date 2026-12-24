import { strFromU8, unzipSync } from 'fflate';
import { toBytes } from '../core/package-paths';
import { BINARY_WORKBOOK_CONTENT_TYPE } from '../xlsb/records';

export type SpreadsheetFormat = 'xlsx' | 'xlsb' | 'xls' | 'ods' | 'unknown';

const ZIP_SIGNATURE = [0x50, 0x4b, 0x03, 0x04];
const CONTENT_TYPES = '[Content_Types].xml';
const LARGEST_CONTENT_TYPES = 1_048_576;
const CONTENT_TYPE_TAG = /<(?:[\w.-]+:)?(Default|Override)\s[^<>]*>/g;
const EXTENSION = /\sExtension\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const PART_NAME = /\sPartName\s*=\s*(?:"([^"]*)"|'([^']*)')/;
const CONTENT_TYPE = /\sContentType\s*=\s*(?:"([^"]*)"|'([^']*)')/;

const ODS_MIMETYPE = 'application/vnd.oasis.opendocument.spreadsheet';

const LOCAL_HEADER_SIZE = 30;

export const COMPOUND_FILE_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export const startsWithSignature = (bytes: Uint8Array, signature: number[]): boolean =>
  signature.every((byte, index) => bytes[index] === byte);

const attribute = (tag: string, pattern: RegExp): string => {
  const match = pattern.exec(tag);
  return (match?.[1] ?? match?.[2] ?? '').toLowerCase();
};

const hasBinaryWorkbook = (bytes: Uint8Array): boolean => {
  const names: string[] = [];
  let contentTypes: Uint8Array | undefined;
  try {
    contentTypes = unzipSync(bytes, {
      filter: ({ name, originalSize }) => {
        names.push(name.toLowerCase());
        return name === CONTENT_TYPES && originalSize <= LARGEST_CONTENT_TYPES;
      },
    })[CONTENT_TYPES];
  } catch {
    return false;
  }
  if (!contentTypes) return false;
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  for (const [tag, kind] of strFromU8(contentTypes).matchAll(CONTENT_TYPE_TAG)) {
    const type = attribute(tag, CONTENT_TYPE);
    if (kind === 'Default') defaults.set(attribute(tag, EXTENSION), type);
    else overrides.set(attribute(tag, PART_NAME), type);
  }
  const binaryWorkbook = BINARY_WORKBOOK_CONTENT_TYPE.toLowerCase();
  return names.some(
    name =>
      (overrides.get(`/${name}`) ?? defaults.get(name.slice(name.lastIndexOf('.') + 1))) ===
      binaryWorkbook
  );
};

const readUint16 = (bytes: Uint8Array, offset: number): number =>
  bytes[offset] | (bytes[offset + 1] << 8);

const asciiAt = (bytes: Uint8Array, offset: number, length: number): string =>
  String.fromCharCode(...bytes.subarray(offset, offset + length));

const MIMETYPE_ENTRY = 'mimetype';

const startsWithOdsMimetype = (bytes: Uint8Array): boolean => {
  if (readUint16(bytes, 8) !== 0 || readUint16(bytes, 26) !== MIMETYPE_ENTRY.length) return false;
  const dataStart = LOCAL_HEADER_SIZE + MIMETYPE_ENTRY.length + readUint16(bytes, 28);
  const size = readUint16(bytes, 18) + readUint16(bytes, 20) * 0x10000;
  const dataEnd = dataStart + ODS_MIMETYPE.length;
  return (
    asciiAt(bytes, LOCAL_HEADER_SIZE, MIMETYPE_ENTRY.length) === MIMETYPE_ENTRY &&
    asciiAt(bytes, dataStart, ODS_MIMETYPE.length) === ODS_MIMETYPE &&
    (size === ODS_MIMETYPE.length || (size === 0 && asciiAt(bytes, dataEnd, 2) === 'PK'))
  );
};

export const detectSpreadsheetFormat = (input: Uint8Array | ArrayBuffer): SpreadsheetFormat => {
  const bytes = toBytes(input, 'file');
  if (startsWithSignature(bytes, ZIP_SIGNATURE)) {
    if (startsWithOdsMimetype(bytes)) return 'ods';
    return hasBinaryWorkbook(bytes) ? 'xlsb' : 'xlsx';
  }
  return startsWithSignature(bytes, COMPOUND_FILE_SIGNATURE) ? 'xls' : 'unknown';
};
