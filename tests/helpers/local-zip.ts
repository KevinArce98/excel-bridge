import { deflateSync, unzipSync } from 'fflate';

export interface LocalZipOptions {
  method?: 0 | 8;
  descriptor?: 'signed' | 'unsigned';
  zip64?: boolean;
  flags?: number;
}

const CRC_TABLE = Array.from({ length: 256 }, (_, index) => {
  let value = index;
  for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
  return value >>> 0;
});

const crc32 = (bytes: Uint8Array): number => {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
};

class ByteWriter {
  private readonly parts: number[] = [];

  get length(): number {
    return this.parts.length;
  }

  u16(value: number): this {
    this.parts.push(value & 0xff, (value >>> 8) & 0xff);
    return this;
  }

  u32(value: number): this {
    return this.u16(value & 0xffff).u16(Math.floor(value / 0x10000) & 0xffff);
  }

  u64(value: number): this {
    return this.u32(value % 0x100000000).u32(Math.floor(value / 0x100000000));
  }

  bytes(values: Uint8Array): this {
    for (const value of values) this.parts.push(value);
    return this;
  }

  done(): Uint8Array {
    return Uint8Array.from(this.parts);
  }
}

export const buildLocalZip = (
  entries: Array<[string, Uint8Array]>,
  options: LocalZipOptions = {}
): Uint8Array => {
  const method = options.method ?? 8;
  const out = new ByteWriter();
  const directory = new ByteWriter();
  let count = 0;

  for (const [name, content] of entries) {
    const nameBytes = new TextEncoder().encode(name);
    const data = method === 8 ? deflateSync(content) : content;
    const crc = crc32(content);
    const offset = out.length;
    const described = options.descriptor !== undefined;
    const flags = (options.flags ?? 0) | (described ? 8 : 0) | 0x800;
    const extra = options.zip64
      ? new ByteWriter()
          .u16(1)
          .u16(16)
          .u64(described ? 0 : content.length)
          .u64(described ? 0 : data.length)
          .done()
      : new Uint8Array(0);
    const sizeField = (size: number) => (options.zip64 ? 0xffffffff : described ? 0 : size);

    out
      .u32(0x04034b50)
      .u16(options.zip64 ? 45 : 20)
      .u16(flags)
      .u16(method)
      .u16(0)
      .u16(0x21)
      .u32(described ? 0 : crc)
      .u32(sizeField(data.length))
      .u32(sizeField(content.length))
      .u16(nameBytes.length)
      .u16(extra.length)
      .bytes(nameBytes)
      .bytes(extra)
      .bytes(data);

    if (described) {
      if (options.descriptor === 'signed') out.u32(0x08074b50);
      out.u32(crc);
      if (options.zip64) out.u64(data.length).u64(content.length);
      else out.u32(data.length).u32(content.length);
    }

    directory
      .u32(0x02014b50)
      .u16(20)
      .u16(20)
      .u16(flags)
      .u16(method)
      .u16(0)
      .u16(0x21)
      .u32(crc)
      .u32(data.length)
      .u32(content.length)
      .u16(nameBytes.length)
      .u16(0)
      .u16(0)
      .u16(0)
      .u16(0)
      .u32(0)
      .u32(offset)
      .bytes(nameBytes);
    count++;
  }

  const directoryBytes = directory.done();
  const directoryOffset = out.length;
  return out
    .bytes(directoryBytes)
    .u32(0x06054b50)
    .u16(0)
    .u16(0)
    .u16(count)
    .u16(count)
    .u32(directoryBytes.length)
    .u32(directoryOffset)
    .u16(0)
    .done();
};

export const entriesOf = (bytes: Uint8Array): Array<[string, Uint8Array]> =>
  Object.entries(unzipSync(bytes)).filter(([name]) => !name.endsWith('/'));

export const reorderZip = (
  bytes: Uint8Array,
  firstNames: string[],
  lastNames: string[] = [],
  options?: LocalZipOptions
): Uint8Array => {
  const entries = entriesOf(bytes);
  const rank = (name: string) =>
    firstNames.includes(name)
      ? firstNames.indexOf(name) - firstNames.length
      : lastNames.includes(name)
        ? lastNames.indexOf(name) + 1
        : 0;
  return buildLocalZip(
    [...entries].sort(([a], [b]) => rank(a) - rank(b)),
    options
  );
};

export async function* chunksOf(bytes: Uint8Array, size: number): AsyncGenerator<Uint8Array> {
  for (let offset = 0; offset < bytes.length; offset += size) {
    yield bytes.slice(offset, offset + size);
  }
}

export const webStreamOf = (
  bytes: Uint8Array,
  size: number,
  onCancel?: () => void
): ReadableStream<Uint8Array> => {
  let offset = 0;
  return new ReadableStream<Uint8Array>({
    pull(controller) {
      if (offset >= bytes.length) {
        controller.close();
        return;
      }
      controller.enqueue(bytes.slice(offset, offset + size));
      offset += size;
    },
    cancel() {
      onCancel?.();
    },
  });
};
