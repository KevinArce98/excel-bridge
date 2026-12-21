import { invalidFile } from './cfb';

export interface Cursor {
  bytes: Uint8Array;
  ranges: number[];
  index: number;
  position: number;
}

const CHARACTERS_PER_CALL = 8192;

export const cursorOver = (bytes: Uint8Array, ranges: number[]): Cursor => ({
  bytes,
  ranges,
  index: 0,
  position: ranges[0],
});

const remaining = (cursor: Cursor): number => cursor.ranges[cursor.index * 2 + 1] - cursor.position;

const hasNextRange = (cursor: Cursor): boolean => (cursor.index + 1) * 2 < cursor.ranges.length;

const moveToNextRange = (cursor: Cursor): void => {
  if (!hasNextRange(cursor)) throw invalidFile('A string runs past the end of its record');
  cursor.index += 1;
  cursor.position = cursor.ranges[cursor.index * 2];
};

export const readByte = (cursor: Cursor): number => {
  while (remaining(cursor) <= 0) moveToNextRange(cursor);
  return cursor.bytes[cursor.position++];
};

export const readInteger = (cursor: Cursor, size: number): number => {
  let value = 0;
  for (let index = 0; index < size; index++) value += readByte(cursor) * 2 ** (8 * index);
  return value;
};

export const skip = (cursor: Cursor, count: number): void => {
  while (count > 0) {
    if (remaining(cursor) <= 0) moveToNextRange(cursor);
    const step = Math.min(count, remaining(cursor));
    cursor.position += step;
    count -= step;
  }
};

const isAtEnd = (cursor: Cursor): boolean => {
  while (remaining(cursor) <= 0) {
    if (!hasNextRange(cursor)) return true;
    moveToNextRange(cursor);
  }
  return false;
};

const decode = (bytes: Uint8Array, start: number, count: number, wide: boolean): string => {
  const units = wide ? new Uint16Array(count) : bytes.subarray(start, start + count);
  if (wide) {
    for (let index = 0; index < count; index++) {
      units[index] = bytes[start + index * 2] | (bytes[start + index * 2 + 1] << 8);
    }
  }
  let text = '';
  for (let index = 0; index < count; index += CHARACTERS_PER_CALL) {
    text += String.fromCharCode(...units.subarray(index, index + CHARACTERS_PER_CALL));
  }
  return text;
};

export const readCharacters = (cursor: Cursor, count: number, wide: boolean): string => {
  let text = '';
  while (count > 0) {
    if (remaining(cursor) <= 0) {
      moveToNextRange(cursor);
      wide = (readByte(cursor) & 1) === 1;
      continue;
    }
    const width = wide ? 2 : 1;
    const taken = Math.min(count, Math.floor(remaining(cursor) / width));
    if (taken === 0) throw invalidFile('A string is cut in the middle of a character');
    text += decode(cursor.bytes, cursor.position, taken, wide);
    cursor.position += taken * width;
    count -= taken;
  }
  return text;
};

export const nextString = (cursor: Cursor, count: number): string =>
  readCharacters(cursor, count, (readByte(cursor) & 1) === 1);

export const readString = (bytes: Uint8Array, ranges: number[], lengthSize: number): string => {
  const cursor = cursorOver(bytes, ranges);
  return nextString(cursor, readInteger(cursor, lengthSize));
};

export const readSharedStrings = (bytes: Uint8Array, ranges: number[]): string[] => {
  const cursor = cursorOver(bytes, ranges);
  skip(cursor, 4);
  const uniqueCount = readInteger(cursor, 4);
  const strings: string[] = [];
  while (strings.length < uniqueCount && !isAtEnd(cursor)) {
    const count = readInteger(cursor, 2);
    const flags = readByte(cursor);
    const runs = flags & 0x08 ? readInteger(cursor, 2) : 0;
    const phoneticSize = flags & 0x04 ? readInteger(cursor, 4) : 0;
    strings.push(readCharacters(cursor, count, (flags & 1) === 1));
    skip(cursor, runs * 4 + phoneticSize);
  }
  return strings;
};
