import { ExcelBridgeError, limitExceeded } from '../core/errors';
import type { ReaderLimitOptions } from '../core/reader-limits';
import { COMPOUND_FILE_SIGNATURE, startsWithSignature } from './detect';

const HEADER_SIZE = 512;
const END_OF_CHAIN = 0xfffffffe;
const LAST_REGULAR_SECTOR = 0xfffffffa;
const HEADER_DIFAT_ENTRIES = 109;
const MINI_STREAM_CUTOFF = 4096;
const MINI_SECTOR_SIZE = 64;
const DIRECTORY_ENTRY_SIZE = 128;
const STREAM_OBJECT = 2;
const ROOT_OBJECT = 5;

interface DirectoryEntry {
  name: string;
  type: number;
  left: number;
  right: number;
  child: number;
  start: number;
  size: number;
}

export const invalidFile = (message: string): ExcelBridgeError =>
  new ExcelBridgeError('INVALID_FILE', message);

export const unsupported = (message: string): ExcelBridgeError =>
  new ExcelBridgeError('UNSUPPORTED', message);

export const excel95Unsupported = (): ExcelBridgeError =>
  unsupported(
    'The file is an Excel 5.0/95 workbook (BIFF5). Only Excel 97-2003 (BIFF8) .xls files are read'
  );

export const readUint16 = (bytes: Uint8Array, offset: number): number =>
  bytes[offset] | (bytes[offset + 1] << 8);

export const readUint32 = (bytes: Uint8Array, offset: number): number =>
  (readUint16(bytes, offset) | (readUint16(bytes, offset + 2) << 16)) >>> 0;

const chainOf = (start: number, table: Uint32Array, maxLength: number, what: string): number[] => {
  const ids: number[] = [];
  const visited = new Uint8Array(table.length);
  for (let id = start; id !== END_OF_CHAIN && ids.length < maxLength; id = table[id]) {
    if (id >= table.length || visited[id]) {
      throw invalidFile(`The sector chain of the ${what} is broken or loops`);
    }
    visited[id] = 1;
    ids.push(id);
  }
  return ids;
};

const gather = (
  source: Uint8Array,
  ids: number[],
  unitSize: number,
  offsetOf: (id: number) => number,
  size: number
): Uint8Array => {
  const output = new Uint8Array(size);
  let written = 0;
  for (const id of ids) {
    if (written >= size) break;
    const start = offsetOf(id);
    const chunk = source.subarray(start, start + Math.min(unitSize, size - written));
    output.set(chunk, written);
    written += chunk.length;
    if (chunk.length < unitSize) break;
  }
  if (written < size) throw invalidFile('A stream of the compound file is truncated');
  return output;
};

const toTable = (bytes: Uint8Array): Uint32Array => {
  const table = new Uint32Array(bytes.length >> 2);
  for (let index = 0; index < table.length; index++) table[index] = readUint32(bytes, index * 4);
  return table;
};

export const readWorkbookStream = (
  bytes: Uint8Array,
  limits: Required<ReaderLimitOptions>
): Uint8Array => {
  if (bytes.length < HEADER_SIZE || !startsWithSignature(bytes, COMPOUND_FILE_SIGNATURE)) {
    throw invalidFile(
      'The file is not an Excel 97-2003 workbook: the compound file signature is missing'
    );
  }
  const sectorShift = readUint16(bytes, 0x1e);
  if ((sectorShift !== 9 && sectorShift !== 12) || readUint16(bytes, 0x20) !== 6) {
    throw invalidFile('The compound file has an unsupported sector size');
  }
  const sectorSize = 2 ** sectorShift;
  const sectorCount = Math.ceil(bytes.length / sectorSize) - 1;
  const sectorOffset = (id: number): number => {
    if (id >= sectorCount) throw invalidFile(`Sector ${id} is outside the file`);
    return (id + 1) * sectorSize;
  };
  const readSectors = (ids: number[], size: number) =>
    gather(bytes, ids, sectorSize, sectorOffset, size);

  const fatSectorCount = readUint32(bytes, 0x2c);
  if (fatSectorCount > sectorCount) {
    throw invalidFile('The compound file declares more FAT sectors than it holds');
  }
  const fatSectors: number[] = [];
  const addFatSector = (id: number) => {
    if (id <= LAST_REGULAR_SECTOR && fatSectors.length < fatSectorCount) fatSectors.push(id);
  };
  for (let index = 0; index < HEADER_DIFAT_ENTRIES; index++) {
    addFatSector(readUint32(bytes, 0x4c + index * 4));
  }
  const visitedDifat = new Set<number>();
  let difatSector = readUint32(bytes, 0x44);
  while (difatSector <= LAST_REGULAR_SECTOR && fatSectors.length < fatSectorCount) {
    if (visitedDifat.has(difatSector)) throw invalidFile('The DIFAT sector chain loops');
    visitedDifat.add(difatSector);
    const offset = sectorOffset(difatSector);
    for (let index = 0; index < sectorSize / 4 - 1; index++) {
      addFatSector(readUint32(bytes, offset + index * 4));
    }
    difatSector = readUint32(bytes, offset + sectorSize - 4);
  }
  const fat = toTable(readSectors(fatSectors, fatSectors.length * sectorSize));

  const directoryIds = chainOf(readUint32(bytes, 0x30), fat, Infinity, 'directory');
  const directory = readSectors(directoryIds, directoryIds.length * sectorSize);
  const entryCount = Math.floor(directory.length / DIRECTORY_ENTRY_SIZE);
  const entryAt = (index: number): DirectoryEntry => {
    const offset = index * DIRECTORY_ENTRY_SIZE;
    const nameLength = Math.min(readUint16(directory, offset + 0x40), 64);
    let name = '';
    for (let at = 0; at + 2 < nameLength; at += 2) {
      name += String.fromCharCode(readUint16(directory, offset + at));
    }
    const highSize = sectorShift === 12 ? readUint32(directory, offset + 0x7c) : 0;
    return {
      name: name.toUpperCase(),
      type: directory[offset + 0x42],
      left: readUint32(directory, offset + 0x44),
      right: readUint32(directory, offset + 0x48),
      child: readUint32(directory, offset + 0x4c),
      start: readUint32(directory, offset + 0x74),
      size: readUint32(directory, offset + 0x78) + highSize * 2 ** 32,
    };
  };
  const root = entryCount > 0 ? entryAt(0) : undefined;
  if (root?.type !== ROOT_OBJECT) throw invalidFile('The compound file has no root entry');

  const streams = new Map<string, DirectoryEntry>();
  const visitedEntries = new Uint8Array(entryCount);
  const pending = [root.child];
  while (pending.length > 0) {
    const index = pending.pop() as number;
    if (index >= entryCount || visitedEntries[index]) continue;
    visitedEntries[index] = 1;
    const entry = entryAt(index);
    pending.push(entry.left, entry.right);
    if (entry.type === STREAM_OBJECT && !streams.has(entry.name)) streams.set(entry.name, entry);
  }

  const workbook = streams.get('WORKBOOK');
  if (!workbook) {
    if (streams.has('BOOK')) {
      throw excel95Unsupported();
    }
    if (streams.has('ENCRYPTEDPACKAGE')) {
      throw unsupported(
        'The workbook is protected with a password. Remove the password and save it again'
      );
    }
    throw invalidFile(
      'The compound file has no Workbook stream, so it is not an Excel 97-2003 workbook'
    );
  }

  const size = workbook.size;
  const what = `The Workbook stream holds ${size} bytes`;
  if (size > limits.maxPartBytes) throw limitExceeded('maxPartBytes', limits.maxPartBytes, what);
  if (size > limits.maxTotalBytes) throw limitExceeded('maxTotalBytes', limits.maxTotalBytes, what);
  const tooLarge = () => invalidFile('A stream of the compound file is larger than the file');
  if (size > bytes.length) throw tooLarge();
  if (size >= MINI_STREAM_CUTOFF) {
    return readSectors(
      chainOf(workbook.start, fat, Math.ceil(size / sectorSize), 'Workbook'),
      size
    );
  }

  if (root.size > bytes.length) throw tooLarge();
  const miniFatIds = chainOf(readUint32(bytes, 0x3c), fat, Infinity, 'mini FAT');
  const miniFat = toTable(readSectors(miniFatIds, miniFatIds.length * sectorSize));
  const miniStream = readSectors(
    chainOf(root.start, fat, Math.ceil(root.size / sectorSize), 'mini stream'),
    root.size
  );
  return gather(
    miniStream,
    chainOf(workbook.start, miniFat, Math.ceil(size / MINI_SECTOR_SIZE), 'Workbook'),
    MINI_SECTOR_SIZE,
    id => id * MINI_SECTOR_SIZE,
    size
  );
};
