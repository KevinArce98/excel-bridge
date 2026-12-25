import { concatBytes } from '../core/bytes';
import { ExcelBridgeError } from '../core/errors';
import { DATA_DESCRIPTOR, DIRECTORY_ENTRY, END_OF_DIRECTORY, LOCAL_HEADER } from './format';

export interface EntryRecord {
  name: Uint8Array;
  flags: number;
  method: number;
  timestamp: number[];
  crc: number;
  compressedSize: number;
  size: number;
  offset: number;
}

const ZIP_VERSION = 20;
const FIRST_DOS_YEAR = 1980;
const LAST_DOS_YEAR = 2107;
const MAX_NAME_BYTES = 0xffff;
const MAX_ZIP32_BYTES = 0xfffffffe;
const MAX_ZIP32_ENTRIES = 0xfffe;

const u16 = (value: number): number[] => [value & 0xff, (value >>> 8) & 0xff];
const u32 = (value: number): number[] => [...u16(value), ...u16(value >>> 16)];

const assertFits = (value: number, max: number, what: string): void => {
  if (value > max) {
    throw new ExcelBridgeError('UNSUPPORTED', `${what}: ${value}, over the ZIP limit of ${max}`);
  }
};

export const assertZip32 = (bytes: number): void =>
  assertFits(bytes, MAX_ZIP32_BYTES, 'Bytes in a part or in the workbook');

export const dosTimestamp = (date: Date): number[] => {
  const year = date.getFullYear();
  if (year < FIRST_DOS_YEAR) return dosTimestamp(new Date(FIRST_DOS_YEAR, 0, 1));
  if (year > LAST_DOS_YEAR) return dosTimestamp(new Date(LAST_DOS_YEAR, 11, 31));
  return [
    ...u16((date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1)),
    ...u16(((year - FIRST_DOS_YEAR) << 9) | ((date.getMonth() + 1) << 5) | date.getDate()),
  ];
};

const checksumAndSizes = ({ crc, compressedSize, size }: EntryRecord): number[] => [
  ...u32(crc),
  ...u32(compressedSize),
  ...u32(size),
];

const description = (entry: EntryRecord): number[] => [
  ...u16(ZIP_VERSION),
  ...u16(entry.flags),
  ...u16(entry.method),
  ...entry.timestamp,
  ...checksumAndSizes(entry),
  ...u16(entry.name.length),
  ...u16(0),
];

export const localHeader = (entry: EntryRecord): Uint8Array => {
  assertFits(entry.name.length, MAX_NAME_BYTES, 'Bytes in a part name');
  return Uint8Array.from([...u32(LOCAL_HEADER), ...description(entry), ...entry.name]);
};

export const dataDescriptor = (entry: EntryRecord): Uint8Array =>
  Uint8Array.from([...u32(DATA_DESCRIPTOR), ...checksumAndSizes(entry)]);

const directoryEntry = (entry: EntryRecord): Uint8Array =>
  Uint8Array.from([
    ...u32(DIRECTORY_ENTRY),
    ...u16(ZIP_VERSION),
    ...description(entry),
    ...u16(0),
    ...u16(0),
    ...u16(0),
    ...u32(0),
    ...u32(entry.offset),
    ...entry.name,
  ]);

export const centralDirectory = (entries: EntryRecord[], offset: number): Uint8Array => {
  assertFits(entries.length, MAX_ZIP32_ENTRIES, 'Number of parts');
  assertZip32(offset);
  const directory = concatBytes(entries.map(directoryEntry));
  const end = Uint8Array.from([
    ...u32(END_OF_DIRECTORY),
    ...u16(0),
    ...u16(0),
    ...u16(entries.length),
    ...u16(entries.length),
    ...u32(directory.length),
    ...u32(offset),
    ...u16(0),
  ]);
  return concatBytes([directory, end]);
};
