import { dataRangeOf, locateDirectory, readDirectory, tailStartOf } from './directory';
import type { ZipEntry } from './directory';
import { DEFLATED, LOCAL_HEADER_BYTES, STORED, invalidZip, unknownMethod } from './format';
import { inflate } from './inflate';

const MAX_DEFLATE_RATIO = 1032;

const assertPlausibleSize = ({ name, method, size, compressedSize }: ZipEntry): void => {
  if (method === DEFLATED && size > compressedSize * MAX_DEFLATE_RATIO) {
    throw invalidZip(`ZIP entry ${name} declares more bytes than it can hold`);
  }
};

const extract = (archive: Uint8Array, entry: ZipEntry): Uint8Array => {
  const { name, method, size, localOffset } = entry;
  const header = archive.subarray(localOffset, localOffset + LOCAL_HEADER_BYTES);
  const data = archive.subarray(...dataRangeOf(entry, header, archive.length));
  if (method === STORED) return new Uint8Array(data);
  if (method === DEFLATED) return inflate(name, data, size);
  throw invalidZip(unknownMethod(name, method));
};

export const unzip = (
  archive: Uint8Array,
  select: (entry: ZipEntry) => boolean
): Record<string, Uint8Array> => {
  const tailStart = tailStartOf(archive.length);
  const { offset, end, count } = locateDirectory(archive.subarray(tailStart), tailStart);
  const entries = readDirectory(archive.subarray(offset, end), count);
  if (entries.length < count) throw invalidZip('corrupt ZIP directory');
  const selected = entries.filter(entry => {
    assertPlausibleSize(entry);
    return select(entry);
  });
  const files: Record<string, Uint8Array> = Object.create(null);
  for (const entry of selected) files[entry.name] = extract(archive, entry);
  return files;
};
