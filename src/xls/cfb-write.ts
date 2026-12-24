import { COMPOUND_FILE_SIGNATURE } from './detect';

const SECTOR_SIZE = 512;
const MINI_SECTOR_SIZE = 64;
const MINI_STREAM_CUTOFF = 4096;
const IDS_PER_SECTOR = 128;
const HEADER_DIFAT_SLOTS = 109;
const DIRECTORY_ENTRY_SIZE = 128;
const FREE = 0xffffffff;
const END_OF_CHAIN = 0xfffffffe;
const FAT_SECTOR = 0xfffffffd;
const DIFAT_SECTOR = 0xfffffffc;
const NO_STREAM = 0xffffffff;
const ROOT_OBJECT = 5;
const STREAM_OBJECT = 2;
const BLACK = 1;

const sectorsFor = (size: number, unit = SECTOR_SIZE): number => Math.ceil(size / unit);

const writeDirectoryEntry = (
  view: DataView,
  offset: number,
  name: string,
  type: number,
  child: number,
  start: number,
  size: number
) => {
  for (let index = 0; index < name.length; index++) {
    view.setUint16(offset + index * 2, name.charCodeAt(index), true);
  }
  view.setUint16(offset + 0x40, (name.length + 1) * 2, true);
  view.setUint8(offset + 0x42, type);
  view.setUint8(offset + 0x43, BLACK);
  view.setUint32(offset + 0x44, NO_STREAM, true);
  view.setUint32(offset + 0x48, NO_STREAM, true);
  view.setUint32(offset + 0x4c, child, true);
  view.setUint32(offset + 0x74, start, true);
  view.setUint32(offset + 0x78, size, true);
};

export const compoundFile = (streamName: string, stream: Uint8Array): Uint8Array => {
  const isSmall = stream.length < MINI_STREAM_CUTOFF;
  const miniSectors = isSmall ? sectorsFor(stream.length, MINI_SECTOR_SIZE) : 0;
  const streamSectors = sectorsFor(isSmall ? miniSectors * MINI_SECTOR_SIZE : stream.length);
  const miniFatSectors = sectorsFor(miniSectors * 4);
  const dataSectors = streamSectors + miniFatSectors + 1;

  let fatSectors = 0;
  let difatSectors = 0;
  for (;;) {
    const total = dataSectors + fatSectors + difatSectors;
    const neededFat = sectorsFor(total * 4);
    const neededDifat = Math.max(
      0,
      Math.ceil((neededFat - HEADER_DIFAT_SLOTS) / (IDS_PER_SECTOR - 1))
    );
    if (neededFat === fatSectors && neededDifat === difatSectors) break;
    fatSectors = neededFat;
    difatSectors = neededDifat;
  }

  const miniFatStart = streamSectors;
  const directoryStart = miniFatStart + miniFatSectors;
  const fatStart = directoryStart + 1;
  const difatStart = fatStart + fatSectors;
  const sectorCount = difatStart + difatSectors;
  const bytes = new Uint8Array((sectorCount + 1) * SECTOR_SIZE);
  const view = new DataView(bytes.buffer);
  const sectorOffset = (id: number) => (id + 1) * SECTOR_SIZE;

  bytes.set(COMPOUND_FILE_SIGNATURE);
  view.setUint16(0x18, 0x003e, true);
  view.setUint16(0x1a, 0x0003, true);
  view.setUint16(0x1c, 0xfffe, true);
  view.setUint16(0x1e, 9, true);
  view.setUint16(0x20, 6, true);
  view.setUint32(0x2c, fatSectors, true);
  view.setUint32(0x30, directoryStart, true);
  view.setUint32(0x38, MINI_STREAM_CUTOFF, true);
  view.setUint32(0x3c, miniFatSectors ? miniFatStart : END_OF_CHAIN, true);
  view.setUint32(0x40, miniFatSectors, true);
  view.setUint32(0x44, difatSectors ? difatStart : END_OF_CHAIN, true);
  view.setUint32(0x48, difatSectors, true);
  for (let slot = 0; slot < HEADER_DIFAT_SLOTS; slot++) {
    view.setUint32(0x4c + slot * 4, slot < fatSectors ? fatStart + slot : FREE, true);
  }

  bytes.set(stream, sectorOffset(0));

  const fat = new Uint32Array(fatSectors * IDS_PER_SECTOR).fill(FREE);
  const chain = (first: number, count: number) => {
    for (let index = 0; index < count; index++) {
      fat[first + index] = index + 1 < count ? first + index + 1 : END_OF_CHAIN;
    }
  };
  chain(0, streamSectors);
  chain(miniFatStart, miniFatSectors);
  chain(directoryStart, 1);
  fat.fill(FAT_SECTOR, fatStart, fatStart + fatSectors);
  fat.fill(DIFAT_SECTOR, difatStart, difatStart + difatSectors);
  fat.forEach((entry, index) => view.setUint32(sectorOffset(fatStart) + index * 4, entry, true));

  for (let index = 0; index < miniFatSectors * IDS_PER_SECTOR; index++) {
    const entry = index < miniSectors ? (index + 1 < miniSectors ? index + 1 : END_OF_CHAIN) : FREE;
    view.setUint32(sectorOffset(miniFatStart) + index * 4, entry, true);
  }

  for (let sector = 0; sector < difatSectors; sector++) {
    const offset = sectorOffset(difatStart + sector);
    for (let slot = 0; slot < IDS_PER_SECTOR - 1; slot++) {
      const fatIndex = HEADER_DIFAT_SLOTS + sector * (IDS_PER_SECTOR - 1) + slot;
      view.setUint32(offset + slot * 4, fatIndex < fatSectors ? fatStart + fatIndex : FREE, true);
    }
    view.setUint32(
      offset + SECTOR_SIZE - 4,
      sector + 1 < difatSectors ? difatStart + sector + 1 : END_OF_CHAIN,
      true
    );
  }

  const directory = sectorOffset(directoryStart);
  for (let entry = 0; entry < SECTOR_SIZE / DIRECTORY_ENTRY_SIZE; entry++) {
    const offset = directory + entry * DIRECTORY_ENTRY_SIZE;
    view.setUint32(offset + 0x44, NO_STREAM, true);
    view.setUint32(offset + 0x48, NO_STREAM, true);
    view.setUint32(offset + 0x4c, NO_STREAM, true);
  }
  writeDirectoryEntry(
    view,
    directory,
    'Root Entry',
    ROOT_OBJECT,
    1,
    isSmall ? 0 : END_OF_CHAIN,
    miniSectors * MINI_SECTOR_SIZE
  );
  writeDirectoryEntry(
    view,
    directory + DIRECTORY_ENTRY_SIZE,
    streamName,
    STREAM_OBJECT,
    NO_STREAM,
    0,
    stream.length
  );
  return bytes;
};
