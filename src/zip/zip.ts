import { concatBytes, encodeUtf8 } from '../core/bytes';
import { createCrc32 } from './crc32';
import { deflate } from './deflate';
import { DEFLATED, STORED, UTF8_NAME_FLAG } from './format';
import { assertZip32, centralDirectory, dosTimestamp, localHeader } from './records';
import type { EntryRecord } from './records';

type ZipContent = Uint8Array | { stored: Uint8Array };
export type ZipFiles = Record<string, ZipContent>;

export const zip = (files: ZipFiles): Uint8Array => {
  const crc32 = createCrc32();
  const timestamp = dosTimestamp(new Date());
  const entries: EntryRecord[] = [];
  const chunks: Uint8Array[] = [];
  let offset = 0;

  for (const [path, content] of Object.entries(files)) {
    const isStored = 'stored' in content;
    const bytes = isStored ? content.stored : content;
    assertZip32(bytes.length);
    const name = encodeUtf8(path);
    const data = isStored ? bytes : deflate(bytes);
    const entry: EntryRecord = {
      name,
      flags: name.length === path.length ? 0 : UTF8_NAME_FLAG,
      method: isStored ? STORED : DEFLATED,
      timestamp,
      crc: crc32(bytes),
      compressedSize: data.length,
      size: bytes.length,
      offset,
    };
    const header = localHeader(entry);
    entries.push(entry);
    chunks.push(header, data);
    offset += header.length + data.length;
  }

  return concatBytes([...chunks, centralDirectory(entries, offset)]);
};
