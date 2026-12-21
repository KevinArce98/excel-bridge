import { ExcelBridgeError } from '../core/errors';

const LOCAL_HEADER = 0x04034b50;
const DATA_DESCRIPTOR = 0x08074b50;
const DIRECTORY_ENTRY = 0x02014b50;
const END_OF_DIRECTORY = 0x06054b50;
const ZIP_VERSION = 20;
const SIZES_FOLLOW_DATA_AND_UTF8_NAME = 0x0808;
const STORED = 0;
const DEFLATED = 8;
const MAX_ZIP32_BYTES = 0xffffffff;

const createCrcTable = (): Uint32Array =>
  Uint32Array.from({ length: 256 }, (_, index) => {
    let value = index;
    for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    return value;
  });

const updateCrc = (table: Uint32Array, crc: number, bytes: Uint8Array): number => {
  let value = crc;
  for (let i = 0; i < bytes.length; i++) {
    value = table[(value ^ bytes[i]) & 0xff] ^ (value >>> 8);
  }
  return value;
};

const u16 = (value: number): number[] => [value & 0xff, (value >>> 8) & 0xff];
const u32 = (value: number): number[] => [...u16(value), ...u16(value >>> 16)];

const dosTimestamp = (date: Date): number[] => [
  ...u16((date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1)),
  ...u16(((date.getFullYear() - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate()),
];

const createDeflate = (): CompressionStream => {
  try {
    return new CompressionStream('deflate-raw');
  } catch (cause) {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'The streaming writer needs CompressionStream with "deflate-raw", which this environment does not have. Use ExcelWriter instead.',
      { cause }
    );
  }
};

const assertZip32 = (bytes: number): void => {
  if (bytes > MAX_ZIP32_BYTES) {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'The streaming writer cannot write a part or a workbook over 4 GiB'
    );
  }
};

interface Compressor {
  write(bytes: Uint8Array): Promise<void>;
  finish(): Promise<void>;
}

const deflateInto = (emit: (chunk: Uint8Array) => void): Compressor => {
  const { readable, writable } = createDeflate();
  const writer = writable.getWriter();
  const reader = readable.getReader();
  const collect = async (): Promise<void> => {
    for (let next = await reader.read(); !next.done; next = await reader.read()) emit(next.value);
  };
  const collected = collect();
  collected.catch(() => undefined);
  let writeInFlight: Promise<void> = Promise.resolve();

  return {
    async write(bytes) {
      await writeInFlight;
      writeInFlight = writer.write(bytes as BufferSource);
      writeInFlight.catch(() => undefined);
    },
    async finish() {
      await Promise.all([writeInFlight, writer.close(), collected]);
    },
  };
};

const storeInto = (emit: (chunk: Uint8Array) => void): Compressor => ({
  write: async bytes => emit(bytes),
  finish: async () => undefined,
});

export interface ZipEntryWriter {
  write(bytes: Uint8Array): Promise<void>;
  close(): Promise<void>;
}

export class NativeZip {
  private offset = 0;
  private entries = 0;
  private readonly directory: Uint8Array[] = [];
  private readonly crcTable = createCrcTable();
  private readonly timestamp = dosTimestamp(new Date());

  constructor(private readonly output: (chunk: Uint8Array) => void) {}

  open(path: string, stored = false): ZipEntryWriter {
    const name = new TextEncoder().encode(path);
    const start = this.offset;
    const format = [
      ...u16(SIZES_FOLLOW_DATA_AND_UTF8_NAME),
      ...u16(stored ? STORED : DEFLATED),
      ...this.timestamp,
    ];
    let crc = -1;
    let size = 0;
    let compressedSize = 0;
    const compressor = (stored ? storeInto : deflateInto)(chunk => {
      compressedSize += chunk.length;
      this.emit(chunk);
    });

    this.emit([
      ...u32(LOCAL_HEADER),
      ...u16(ZIP_VERSION),
      ...format,
      ...u32(0),
      ...u32(0),
      ...u32(0),
      ...u16(name.length),
      ...u16(0),
    ]);
    this.emit(name);

    return {
      write: async bytes => {
        crc = updateCrc(this.crcTable, crc, bytes);
        size += bytes.length;
        await compressor.write(bytes);
      },
      close: async () => {
        await compressor.finish();
        assertZip32(size);
        assertZip32(this.offset);
        const totals = [...u32(~crc), ...u32(compressedSize), ...u32(size)];
        this.emit([...u32(DATA_DESCRIPTOR), ...totals]);
        this.directory.push(
          Uint8Array.from([
            ...u32(DIRECTORY_ENTRY),
            ...u16(ZIP_VERSION),
            ...u16(ZIP_VERSION),
            ...format,
            ...totals,
            ...u16(name.length),
            ...u16(0),
            ...u16(0),
            ...u16(0),
            ...u16(0),
            ...u32(0),
            ...u32(start),
          ]),
          name
        );
        this.entries++;
      },
    };
  }

  async add(path: string, bytes: Uint8Array, stored = false): Promise<void> {
    const entry = this.open(path, stored);
    await entry.write(bytes);
    await entry.close();
  }

  end(): void {
    const start = this.offset;
    assertZip32(start);
    this.directory.forEach(chunk => this.emit(chunk));
    this.emit([
      ...u32(END_OF_DIRECTORY),
      ...u16(0),
      ...u16(0),
      ...u16(this.entries),
      ...u16(this.entries),
      ...u32(this.offset - start),
      ...u32(start),
      ...u16(0),
    ]);
  }

  private emit(bytes: Uint8Array | number[]): void {
    const chunk = bytes instanceof Uint8Array ? bytes : Uint8Array.from(bytes);
    this.offset += chunk.length;
    this.output(chunk);
  }
}
