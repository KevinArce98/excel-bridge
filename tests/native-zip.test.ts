import { afterEach, describe, expect, it, vi } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { crc32 } from 'node:zlib';
import { createExcelWorkbookStream, parseExcel, streamToBuffer } from '../src';
import type { CellValue } from '../src';
import { NativeZip } from '../src/writer/native-zip';

const zipOf = async (build: (zip: NativeZip) => Promise<void>): Promise<Uint8Array> => {
  const chunks: Uint8Array[] = [];
  const zip = new NativeZip(chunk => chunks.push(chunk));
  await build(zip);
  zip.end();
  return new Uint8Array(Buffer.concat(chunks));
};

const collect = async (rows: Iterable<CellValue[]> | AsyncIterable<CellValue[]>) =>
  streamToBuffer(createExcelWorkbookStream([{ name: 'Data', rows }]));

describe('NativeZip', () => {
  it('writes deflated, stored and empty entries that another unzipper reads', async () => {
    const text = new TextEncoder().encode('repeat '.repeat(10_000));
    const image = Uint8Array.from({ length: 300 }, (_, i) => i & 0xff);
    const bytes = await zipOf(async zip => {
      await zip.add('texto/ñandú.xml', text);
      await zip.add('image.png', image, true);
      await zip.add('empty.xml', new Uint8Array(0));
    });
    const files = unzipSync(bytes);

    expect(Object.keys(files)).toEqual(['texto/ñandú.xml', 'image.png', 'empty.xml']);
    expect(files['texto/ñandú.xml']).toEqual(text);
    expect(files['image.png']).toEqual(image);
    expect(files['empty.xml']).toHaveLength(0);
    expect(bytes.length).toBeLessThan(text.length / 10);
  });

  it('records the CRC-32 and both sizes in the directory and the data descriptor', async () => {
    const content = new TextEncoder().encode('checksum me');
    const bytes = await zipOf(async zip => {
      const entry = zip.open('a.xml');
      await entry.write(content.subarray(0, 4));
      await entry.write(content.subarray(4));
      await entry.close();
    });
    const view = new DataView(bytes.buffer);
    const directory = view.getUint32(bytes.length - 6, true);
    const descriptor = directory - 16;

    expect(view.getUint32(directory, true)).toBe(0x02014b50);
    expect(view.getUint32(descriptor, true)).toBe(0x08074b50);
    expect(view.getUint32(directory + 16, true)).toBe(crc32(content));
    expect(view.getUint32(directory + 24, true)).toBe(content.length);
    for (const field of [0, 4, 8]) {
      expect(view.getUint32(descriptor + 4 + field, true)).toBe(
        view.getUint32(directory + 16 + field, true)
      );
    }
  });
});

describe('Streaming writer on native compression', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('keeps every row across many batches', async () => {
    const rows = Array.from({ length: 20_000 }, (_, i): CellValue[] => [`Fila ñ ${i}`, i]);
    const bytes = await collect(rows);
    const [sheet] = parseExcel(bytes).sheets;

    expect(sheet.data).toHaveLength(rows.length);
    expect(sheet.data[19_999].map(cell => cell.value)).toEqual(['Fila ñ 19999', 19_999]);
    expect(strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml'])).toMatch(/<\/worksheet>$/);
  });

  it.each([
    ['is missing', undefined],
    [
      'does not know deflate-raw',
      class {
        constructor() {
          throw new TypeError('Unsupported format');
        }
      },
    ],
  ])('throws UNSUPPORTED before it reads a row when CompressionStream %s', async (_, stub) => {
    vi.stubGlobal('CompressionStream', stub);
    let pulled = 0;
    const rows = function* (): Generator<CellValue[]> {
      pulled++;
      yield ['a'];
    };

    await expect(collect(rows())).rejects.toMatchObject({
      name: 'ExcelBridgeError',
      code: 'UNSUPPORTED',
    });
    expect(pulled).toBe(0);
  });

  it('rejects when the compressor fails', async () => {
    const broken = class {
      readonly readable: ReadableStream<Uint8Array>;
      readonly writable: WritableStream<Uint8Array>;
      constructor() {
        const failing = new TransformStream<Uint8Array, Uint8Array>({
          transform: () => {
            throw new Error('compressor failed');
          },
        });
        this.readable = failing.readable;
        this.writable = failing.writable;
      }
    };
    vi.stubGlobal('CompressionStream', broken);

    await expect(collect([['a']])).rejects.toThrow('compressor failed');
  });

  it('passes on an error from the rows and closes the source when the reader stops', async () => {
    const failing = async function* (): AsyncGenerator<CellValue[]> {
      yield ['a'];
      throw new Error('source failed');
    };
    await expect(collect(failing())).rejects.toThrow('source failed');

    let closed = false;
    let pulled = 0;
    const endless = function* (): Generator<CellValue[]> {
      try {
        for (let i = 0; ; i++) {
          pulled = i;
          yield [`Row ${i}`, Math.sin(i)];
        }
      } finally {
        closed = true;
      }
    };
    let received = 0;
    for await (const chunk of createExcelWorkbookStream([{ name: 'Data', rows: endless() }])) {
      received += chunk.length;
      if (received > 100_000) break;
    }
    expect(closed).toBe(true);
    expect(pulled).toBeLessThan(50_000);
  });
});
