import { ExcelBridgeError } from '../core/errors';
import { invalidZip } from './zip-source';

export interface ChunkQueue {
  next(): Promise<Uint8Array | undefined>;
  unshift(bytes: Uint8Array): void;
}

export interface LocalEntry {
  name: string;
  method: number;
  read(): Promise<Uint8Array | undefined>;
}

const LOCAL_HEADER = 0x04034b50;
const SIGNATURE_BYTES = 4;
const HEADER_BYTES = 26;
const ENCRYPTED_FLAG = 1;
const DATA_DESCRIPTOR_FLAG = 8;
const ZIP64_EXTRA_ID = 1;
const ZIP64_MARKER = 0xffffffff;
const DESCRIPTOR_LOOKAHEAD = 24;
const ZIP_RECORD_PREFIX = 0x4b50;
const SIGNATURE_START = 0x50;
const SIGNATURE_SECOND = 0x4b;
const DESCRIPTOR_KIND = 0x0807;
const LOCAL_HEADER_KIND = 0x0403;
const DIRECTORY_KIND = 0x0201;

const uint16 = (bytes: Uint8Array, at: number): number => bytes[at] | (bytes[at + 1] << 8);

const uint32 = (bytes: Uint8Array, at: number): number =>
  uint16(bytes, at) + uint16(bytes, at + 2) * 0x10000;

const uint64 = (bytes: Uint8Array, at: number): number =>
  uint32(bytes, at) + uint32(bytes, at + 4) * 0x100000000;

export const chunkQueue = (chunks: AsyncIterator<Uint8Array>): ChunkQueue => {
  const returned: Uint8Array[] = [];
  return {
    async next() {
      if (returned.length > 0) return returned.pop();
      for (;;) {
        const { done, value } = await chunks.next();
        if (done) return undefined;
        if (value.length > 0) return value;
      }
    },
    unshift(bytes) {
      if (bytes.length > 0) returned.push(bytes);
    },
  };
};

const truncated = (name: string): ExcelBridgeError => invalidZip(`truncated ZIP entry ${name}`);

const readBytes = async (
  queue: ChunkQueue,
  count: number,
  name: string
): Promise<Uint8Array | undefined> => {
  const first = await queue.next();
  if (!first) return undefined;
  if (first.length >= count) {
    queue.unshift(first.subarray(count));
    return first.subarray(0, count);
  }
  const bytes = new Uint8Array(count);
  bytes.set(first);
  let filled = first.length;
  while (filled < count) {
    const chunk = await queue.next();
    if (!chunk) throw truncated(name);
    const used = Math.min(chunk.length, count - filled);
    bytes.set(chunk.subarray(0, used), filled);
    filled += used;
    queue.unshift(chunk.subarray(used));
  }
  return bytes;
};

const zip64Extra = (extra: Uint8Array): Uint8Array | undefined => {
  for (let at = 0; at + 4 <= extra.length; at += 4 + uint16(extra, at + 2)) {
    if (uint16(extra, at) === ZIP64_EXTRA_ID)
      return extra.subarray(at + 4, at + 4 + uint16(extra, at + 2));
  }
  return undefined;
};

const findDescriptor = (
  bytes: Uint8Array,
  dataOffset: number,
  zip64: boolean
): [number, number] | undefined => {
  const sizeBytes = zip64 ? 8 : 4;
  const sizeAt = zip64 ? uint64 : uint32;
  for (
    let at = bytes.indexOf(SIGNATURE_START);
    at >= 0 && at + SIGNATURE_BYTES <= bytes.length;
    at = bytes.indexOf(SIGNATURE_START, at + 1)
  ) {
    if (bytes[at + 1] !== SIGNATURE_SECOND) continue;
    const kind = uint16(bytes, at + 2);
    if (kind === DESCRIPTOR_KIND) {
      const end = at + 8 + 2 * sizeBytes;
      if (end <= bytes.length && sizeAt(bytes, at + 8) === dataOffset + at) return [at, end];
    } else if (kind === LOCAL_HEADER_KIND || kind === DIRECTORY_KIND) {
      const start = at - 4 - 2 * sizeBytes;
      if (start >= 0 && sizeAt(bytes, start + 4) === dataOffset + start) return [start, at];
    }
  }
  return undefined;
};

const sizedEntry = (queue: ChunkQueue, name: string, method: number, size: number): LocalEntry => {
  let remaining = size;
  return {
    name,
    method,
    async read() {
      if (remaining === 0) return undefined;
      const chunk = await queue.next();
      if (!chunk) throw truncated(name);
      if (chunk.length > remaining) queue.unshift(chunk.subarray(remaining));
      const data = chunk.length > remaining ? chunk.subarray(0, remaining) : chunk;
      remaining -= data.length;
      return data;
    },
  };
};

const describedEntry = (
  queue: ChunkQueue,
  name: string,
  method: number,
  zip64: boolean
): LocalEntry => {
  let pending = new Uint8Array(0);
  let dataOffset = 0;
  let finished = false;
  return {
    name,
    method,
    async read() {
      while (!finished) {
        const descriptor = findDescriptor(pending, dataOffset, zip64);
        if (descriptor) {
          finished = true;
          queue.unshift(pending.subarray(descriptor[1]));
          const data = pending.subarray(0, descriptor[0]);
          pending = pending.subarray(0, 0);
          return data.length > 0 ? data : undefined;
        }
        if (pending.length > DESCRIPTOR_LOOKAHEAD) {
          const cut = pending.length - DESCRIPTOR_LOOKAHEAD;
          const data = pending.subarray(0, cut);
          pending = pending.subarray(cut);
          dataOffset += cut;
          return data;
        }
        const chunk = await queue.next();
        if (!chunk) throw truncated(name);
        const joined = new Uint8Array(pending.length + chunk.length);
        joined.set(pending);
        joined.set(chunk, pending.length);
        pending = joined;
      }
      return undefined;
    },
  };
};

export async function* localEntries(queue: ChunkQueue): AsyncGenerator<LocalEntry> {
  const decoder = new TextDecoder();
  let first = true;
  for (;;) {
    const signature = await readBytes(queue, SIGNATURE_BYTES, 'header');
    if (signature === undefined || uint32(signature, 0) !== LOCAL_HEADER) {
      if (first) throw invalidZip('not a ZIP archive');
      if (signature && uint16(signature, 0) !== ZIP_RECORD_PREFIX) {
        throw invalidZip('corrupt ZIP entry');
      }
      return;
    }
    first = false;

    const header = await readBytes(queue, HEADER_BYTES, 'header');
    if (!header) throw truncated('header');
    const flags = uint16(header, 2);
    const method = uint16(header, 4);
    const nameBytes = uint16(header, 22);
    const extraBytes = uint16(header, 24);
    const variable =
      nameBytes + extraBytes > 0
        ? await readBytes(queue, nameBytes + extraBytes, 'header')
        : new Uint8Array(0);
    if (!variable) throw truncated('header');
    const name = decoder.decode(variable.subarray(0, nameBytes));
    if (flags & ENCRYPTED_FLAG) {
      throw new ExcelBridgeError('UNSUPPORTED', `ZIP entry ${name} is encrypted`);
    }

    const zip64 = zip64Extra(variable.subarray(nameBytes));
    let compressedSize = uint32(header, 14);
    if (compressedSize === ZIP64_MARKER && zip64 && zip64.length >= 16) {
      compressedSize = uint64(zip64, 8);
    }

    const entry =
      flags & DATA_DESCRIPTOR_FLAG
        ? describedEntry(queue, name, method, zip64 !== undefined)
        : sizedEntry(queue, name, method, compressedSize);
    yield entry;
    while ((await entry.read()) !== undefined);
  }
}
