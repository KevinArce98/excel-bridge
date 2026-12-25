import { ExcelBridgeError } from '../core/errors';
import { createCrc32 } from '../zip/crc32';
import { DATA_DESCRIPTOR_FLAG, DEFLATED, STORED, UTF8_NAME_FLAG } from '../zip/format';
import {
  assertZip32,
  centralDirectory,
  dataDescriptor,
  dosTimestamp,
  localHeader,
} from '../zip/records';
import type { EntryRecord } from '../zip/records';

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
  private readonly entries: EntryRecord[] = [];
  private readonly crc32 = createCrc32();
  private readonly timestamp = dosTimestamp(new Date());

  constructor(private readonly output: (chunk: Uint8Array) => void) {}

  open(path: string, stored = false): ZipEntryWriter {
    const entry: EntryRecord = {
      name: new TextEncoder().encode(path),
      flags: DATA_DESCRIPTOR_FLAG | UTF8_NAME_FLAG,
      method: stored ? STORED : DEFLATED,
      timestamp: this.timestamp,
      crc: 0,
      compressedSize: 0,
      size: 0,
      offset: this.offset,
    };
    const compressor = (stored ? storeInto : deflateInto)(chunk => {
      entry.compressedSize += chunk.length;
      this.emit(chunk);
    });
    this.emit(localHeader(entry));

    return {
      write: async bytes => {
        entry.crc = this.crc32(bytes, entry.crc);
        entry.size += bytes.length;
        await compressor.write(bytes);
      },
      close: async () => {
        await compressor.finish();
        assertZip32(entry.size);
        assertZip32(this.offset);
        this.emit(dataDescriptor(entry));
        this.entries.push(entry);
      },
    };
  }

  async add(path: string, bytes: Uint8Array, stored = false): Promise<void> {
    const entry = this.open(path, stored);
    await entry.write(bytes);
    await entry.close();
  }

  end(): void {
    this.emit(centralDirectory(this.entries, this.offset));
  }

  private emit(chunk: Uint8Array): void {
    this.offset += chunk.length;
    this.output(chunk);
  }
}
