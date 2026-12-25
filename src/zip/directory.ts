import { decodeLatin1, decodeUtf8, readUint16, readUint32, readUint64 } from '../core/bytes';
import {
  DIRECTORY_ENTRY,
  DIRECTORY_ENTRY_BYTES,
  END_OF_DIRECTORY,
  END_RECORD_BYTES,
  LOCAL_HEADER,
  LOCAL_HEADER_BYTES,
  STORED,
  UTF8_NAME_FLAG,
  ZIP64_MARKER,
  invalidZip,
} from './format';

export interface ZipEntry {
  name: string;
  method: number;
  size: number;
  compressedSize: number;
  localOffset: number;
}

interface DirectoryLocation {
  offset: number;
  end: number;
  count: number;
}

const MAX_COMMENT_BYTES = 0xffff;
const ZIP64_EXTRA_ID = 1;
const ZIP64_END_RECORD = 0x06064b50;
const ZIP64_END_RECORD_BYTES = 56;
const ZIP64_LOCATOR = 0x07064b50;
const ZIP64_LOCATOR_BYTES = 20;

export const tailStartOf = (archiveSize: number): number =>
  Math.max(
    0,
    archiveSize -
      END_RECORD_BYTES -
      MAX_COMMENT_BYTES -
      ZIP64_LOCATOR_BYTES -
      ZIP64_END_RECORD_BYTES
  );

const findEndRecord = (tail: Uint8Array): number => {
  for (let at = tail.length - END_RECORD_BYTES; at >= 0; at--) {
    if (readUint32(tail, at) === END_OF_DIRECTORY) return at;
  }
  throw invalidZip('Unable to extract ZIP contents, not a ZIP archive');
};

const findZip64Record = (tail: Uint8Array, tailStart: number, end: number): number | undefined => {
  const locator = end - ZIP64_LOCATOR_BYTES;
  if (readUint32(tail, locator) !== ZIP64_LOCATOR) return undefined;
  const record = readUint64(tail, locator + 8) - tailStart;
  return readUint32(tail, record) === ZIP64_END_RECORD ? record : undefined;
};

export const locateDirectory = (tail: Uint8Array, tailStart: number): DirectoryLocation => {
  const end = findEndRecord(tail);
  const zip64 = findZip64Record(tail, tailStart, end);
  return zip64 === undefined
    ? {
        offset: readUint32(tail, end + 16),
        end: tailStart + end,
        count: readUint16(tail, end + 10),
      }
    : {
        offset: readUint64(tail, zip64 + 48),
        end: tailStart + zip64,
        count: readUint64(tail, zip64 + 32),
      };
};

export const zip64Extra = (extra: Uint8Array): Uint8Array | undefined => {
  for (let at = 0; at + 4 <= extra.length; at += 4 + readUint16(extra, at + 2)) {
    if (readUint16(extra, at) === ZIP64_EXTRA_ID) {
      return extra.subarray(at + 4, at + 4 + readUint16(extra, at + 2));
    }
  }
  return undefined;
};

export const decodeEntryName = (bytes: Uint8Array, flags: number): string => {
  const name = decodeUtf8(bytes);
  return flags & UTF8_NAME_FLAG || !name.includes('\ufffd') ? name : decodeLatin1(bytes);
};

const readEntry = (record: Uint8Array, nameEnd: number, extraEnd: number): ZipEntry => {
  const method = readUint16(record, 10);
  const zip64 = zip64Extra(record.subarray(nameEnd, extraEnd));
  let zip64Offset = 0;
  const readField = (offset: number): number => {
    const value = readUint32(record, offset);
    if (value !== ZIP64_MARKER || !zip64) return value;
    zip64Offset += 8;
    return readUint64(zip64, zip64Offset - 8);
  };
  const declaredSize = readField(24);
  const compressedSize = readField(20);
  return {
    name: decodeEntryName(record.subarray(DIRECTORY_ENTRY_BYTES, nameEnd), readUint16(record, 8)),
    method,
    size: method === STORED ? compressedSize : declaredSize,
    compressedSize,
    localOffset: readField(42),
  };
};

export const readDirectory = (directory: Uint8Array, count: number): ZipEntry[] => {
  const entries: ZipEntry[] = [];
  let rest = directory;
  while (readUint32(rest, 0) === DIRECTORY_ENTRY) {
    const nameEnd = DIRECTORY_ENTRY_BYTES + readUint16(rest, 28);
    const extraEnd = nameEnd + readUint16(rest, 30);
    entries.push(readEntry(rest, nameEnd, extraEnd));
    rest = rest.subarray(extraEnd + readUint16(rest, 32));
  }
  if (rest.length > 0 && entries.length < count) throw invalidZip('corrupt ZIP directory');
  return entries;
};

export const dataRangeOf = (
  { name, localOffset, compressedSize }: ZipEntry,
  header: Uint8Array,
  archiveSize: number
): [number, number] => {
  if (header.length < LOCAL_HEADER_BYTES || readUint32(header, 0) !== LOCAL_HEADER) {
    throw invalidZip(`corrupt ZIP entry ${name}`);
  }
  const start = localOffset + LOCAL_HEADER_BYTES + readUint16(header, 26) + readUint16(header, 28);
  const end = start + compressedSize;
  if (end > archiveSize) throw invalidZip(`truncated ZIP entry ${name}`);
  return [start, end];
};
