import { Inflate } from 'fflate';
import { ExcelBridgeError, invalidInput, limitExceeded } from '../core/errors';

export interface ByteSource {
  size: number;
  read(start: number, end: number): Promise<Uint8Array>;
  stream(start: number, end: number): AsyncIterable<Uint8Array>;
}

export interface ZipEntry {
  name: string;
  method: number;
  compressedSize: number;
  localOffset: number;
}

const DEFAULT_CHUNK_BYTES = 1 << 16;

export const bytesSource = (bytes: Uint8Array, chunkBytes = DEFAULT_CHUNK_BYTES): ByteSource => ({
  size: bytes.length,
  read: async (start, end) => bytes.subarray(start, end),
  async *stream(start, end) {
    for (let offset = start; offset < end; offset += chunkBytes) {
      yield bytes.subarray(offset, Math.min(offset + chunkBytes, end));
    }
  },
});

export const blobSource = (blob: Blob): ByteSource => ({
  size: blob.size,
  read: async (start, end) => new Uint8Array(await blob.slice(start, end).arrayBuffer()),
  async *stream(start, end) {
    const reader = blob.slice(start, end).stream().getReader();
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) return;
        yield value;
      }
    } finally {
      await reader.cancel().catch(() => undefined);
    }
  },
});

export const sourceOf = (input: Uint8Array | ArrayBuffer | Blob): ByteSource => {
  if (input instanceof Uint8Array) return bytesSource(input);
  if (input instanceof ArrayBuffer) return bytesSource(new Uint8Array(input));
  if (typeof Blob !== 'undefined' && input instanceof Blob) return blobSource(input);
  throw invalidInput('Expected a Uint8Array, an ArrayBuffer or a Blob with the .xlsx bytes');
};

const END_OF_DIRECTORY = 0x06054b50;
const DIRECTORY_ENTRY = 0x02014b50;
const LOCAL_HEADER = 0x04034b50;
const END_RECORD_BYTES = 22;
const MAX_COMMENT_BYTES = 0xffff;
const ZIP64_MARKER = 0xffffffff;
const STORED = 0;
const DEFLATED = 8;

export const invalidZip = (detail: string): ExcelBridgeError =>
  new ExcelBridgeError('INVALID_FILE', `Invalid Excel file: ${detail}`);

const findEndRecord = (tail: Uint8Array, view: DataView): number => {
  for (let offset = tail.length - END_RECORD_BYTES; offset >= 0; offset--) {
    if (view.getUint32(offset, true) === END_OF_DIRECTORY) return offset;
  }
  throw invalidZip('not a ZIP archive');
};

export const readZipDirectory = async (source: ByteSource): Promise<Map<string, ZipEntry>> => {
  const tailStart = Math.max(0, source.size - END_RECORD_BYTES - MAX_COMMENT_BYTES);
  const tail = await source.read(tailStart, source.size);
  const tailView = new DataView(tail.buffer, tail.byteOffset, tail.byteLength);
  const end = findEndRecord(tail, tailView);
  const directoryBytes = tailView.getUint32(end + 12, true);
  const directoryOffset = tailView.getUint32(end + 16, true);
  if (directoryBytes === ZIP64_MARKER || directoryOffset === ZIP64_MARKER) {
    throw new ExcelBridgeError('UNSUPPORTED', 'ZIP64 archives are not supported');
  }
  if (directoryOffset + directoryBytes > source.size) throw invalidZip('truncated ZIP directory');

  const directory = await source.read(directoryOffset, directoryOffset + directoryBytes);
  const view = new DataView(directory.buffer, directory.byteOffset, directory.byteLength);
  const decoder = new TextDecoder();
  const entries = new Map<string, ZipEntry>();

  for (let offset = 0; offset + 46 <= directory.length;) {
    if (view.getUint32(offset, true) !== DIRECTORY_ENTRY) throw invalidZip('corrupt ZIP directory');
    const nameBytes = view.getUint16(offset + 28, true);
    const extraBytes = view.getUint16(offset + 30, true);
    const commentBytes = view.getUint16(offset + 32, true);
    const compressedSize = view.getUint32(offset + 20, true);
    const localOffset = view.getUint32(offset + 42, true);
    if (compressedSize === ZIP64_MARKER || localOffset === ZIP64_MARKER) {
      throw new ExcelBridgeError('UNSUPPORTED', 'ZIP64 archives are not supported');
    }
    const name = decoder.decode(directory.subarray(offset + 46, offset + 46 + nameBytes));
    entries.set(name, {
      name,
      method: view.getUint16(offset + 10, true),
      compressedSize,
      localOffset,
    });
    offset += 46 + nameBytes + extraBytes + commentBytes;
  }

  return entries;
};

const dataRange = async (source: ByteSource, entry: ZipEntry): Promise<[number, number]> => {
  const header = await source.read(entry.localOffset, entry.localOffset + 30);
  const view = new DataView(header.buffer, header.byteOffset, header.byteLength);
  if (header.length < 30 || view.getUint32(0, true) !== LOCAL_HEADER) {
    throw invalidZip(`corrupt ZIP entry ${entry.name}`);
  }
  const start = entry.localOffset + 30 + view.getUint16(26, true) + view.getUint16(28, true);
  const end = start + entry.compressedSize;
  if (end > source.size) throw invalidZip(`truncated ZIP entry ${entry.name}`);
  return [start, end];
};

const checkMethod = (name: string, method: number): void => {
  if (method !== STORED && method !== DEFLATED) {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      `ZIP entry ${name} uses compression method ${method}`
    );
  }
};

export async function* inflateChunks(
  name: string,
  method: number,
  chunks: AsyncIterable<Uint8Array>
): AsyncGenerator<Uint8Array> {
  checkMethod(name, method);
  if (method === STORED) {
    yield* chunks;
    return;
  }

  const output: Uint8Array[] = [];
  const inflate = new Inflate(chunk => output.push(chunk));
  const push = (chunk: Uint8Array, final: boolean): void => {
    try {
      inflate.push(chunk, final);
    } catch (cause) {
      throw new ExcelBridgeError('INVALID_FILE', `Invalid Excel file: cannot inflate ${name}`, {
        cause,
      });
    }
  };

  for await (const chunk of chunks) {
    push(chunk, false);
    while (output.length > 0) yield output.shift() as Uint8Array;
  }
  push(new Uint8Array(0), true);
  while (output.length > 0) yield output.shift() as Uint8Array;
}

export async function* inflateEntry(
  source: ByteSource,
  entry: ZipEntry
): AsyncGenerator<Uint8Array> {
  checkMethod(entry.name, entry.method);
  const [start, end] = await dataRange(source, entry);
  yield* inflateChunks(entry.name, entry.method, source.stream(start, end));
}

export async function* decodeText(chunks: AsyncIterable<Uint8Array>): AsyncGenerator<string> {
  const decoder = new TextDecoder();
  for await (const chunk of chunks) {
    const text = decoder.decode(chunk, { stream: true });
    if (text) yield text;
  }
  const rest = decoder.decode();
  if (rest) yield rest;
}

export const readText = async (
  name: string,
  chunks: AsyncIterable<Uint8Array>,
  maxPartBytes: number
): Promise<string> => {
  const parts: string[] = [];
  let bytes = 0;
  const counted = async function* (): AsyncGenerator<Uint8Array> {
    for await (const chunk of chunks) {
      bytes += chunk.length;
      if (bytes > maxPartBytes) {
        throw limitExceeded(
          'maxPartBytes',
          maxPartBytes,
          `Part "${name}" inflates to at least ${bytes} bytes`
        );
      }
      yield chunk;
    }
  };
  for await (const text of decodeText(counted())) parts.push(text);
  return parts.join('');
};
