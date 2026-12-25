import { ExcelBridgeError, invalidInput, limitExceeded } from '../core/errors';
import { dataRangeOf, locateDirectory, readDirectory, tailStartOf } from '../zip/directory';
import type { ZipEntry } from '../zip/directory';
import { DEFLATED, LOCAL_HEADER_BYTES, STORED, unknownMethod } from '../zip/format';
import { createInflateStream } from '../zip/inflate';

export interface ByteSource {
  size: number;
  read(start: number, end: number): Promise<Uint8Array>;
  stream(start: number, end: number): AsyncIterable<Uint8Array>;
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

export const readZipDirectory = async (source: ByteSource): Promise<Map<string, ZipEntry>> => {
  const tailStart = tailStartOf(source.size);
  const tail = await source.read(tailStart, source.size);
  const { offset, end, count } = locateDirectory(tail, tailStart);
  const entries = readDirectory(await source.read(offset, end), count);
  return new Map(entries.map(entry => [entry.name, entry]));
};

const checkMethod = (name: string, method: number): void => {
  if (method !== STORED && method !== DEFLATED) {
    throw new ExcelBridgeError('UNSUPPORTED', unknownMethod(name, method));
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

  const inflater = createInflateStream(name);
  for await (const chunk of chunks) yield* inflater.push(chunk);
  yield* inflater.finish();
}

export async function* inflateEntry(
  source: ByteSource,
  entry: ZipEntry
): AsyncGenerator<Uint8Array> {
  checkMethod(entry.name, entry.method);
  const { localOffset } = entry;
  const header = await source.read(localOffset, localOffset + LOCAL_HEADER_BYTES);
  const [start, end] = dataRangeOf(entry, header, source.size);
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
