import { mkdtempSync, rmSync, writeFileSync, createReadStream } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable } from 'node:stream';
import { describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import {
  ExcelWriter,
  createExcelWorkbookStream,
  parseExcel,
  streamSheetRows,
  streamToBuffer,
} from '../src';
import type { CellValue, StreamedRow, StreamSheetRowsOptions } from '../src';
import { streamRowsFromChunks } from '../src/reader/stream';
import { fixture } from './helpers/read';
import { DATE_STYLES, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';
import { buildLocalZip, chunksOf, entriesOf, reorderZip, webStreamOf } from './helpers/local-zip';
import type { LocalZipOptions } from './helpers/local-zip';

const collect = async (rows: AsyncIterable<StreamedRow>): Promise<StreamedRow[]> => {
  const collected: StreamedRow[] = [];
  for await (const row of rows) collected.push(row);
  return collected;
};

const expectedRows = (bytes: Uint8Array, sheet = 0): StreamedRow[] =>
  parseExcel(bytes)
    .sheets[sheet].data.map((cells, index) => ({ index, cells }))
    .filter(row => row.cells !== undefined);

const errorOf = async (rows: AsyncIterable<StreamedRow>) => {
  try {
    await collect(rows);
  } catch (error) {
    return error as { code: string; limit?: string; message: string };
  }
  throw new Error('expected the stream to fail');
};

const oneWay = (bytes: Uint8Array, options?: StreamSheetRowsOptions, chunkBytes = 4096) =>
  streamSheetRows(chunksOf(bytes, chunkBytes), options);

const sampleRows: CellValue[][] = [
  ['Name', 'Joined', 'Score', 'Active', 'Note'],
  ['Ann', new Date(Date.UTC(2024, 0, 15)), 12.5, true, 'tab\there & <there>'],
  ['Bob', new Date(Date.UTC(2023, 6, 1, 12, 30)), { formula: 'C2*2', result: 25 }, false, ''],
  [],
  [null, null, { error: '#N/A' }, null, 'ünïcödé 😀 日本'],
];

const writerBook = (sharedStrings: boolean) =>
  new ExcelWriter({ sharedStrings }).createWorkbookBuffer([
    { data: sampleRows, options: { name: 'People' } },
    { data: [['second'], [1, 2, 3]], options: { name: 'Other' } },
  ]);

const largeRows = Array.from({ length: 3000 }, (_, row) => [
  row,
  `text ${row} ${'x'.repeat(row % 50)}`,
  row % 7 === 0 ? null : row / 3,
]);

const SHEET = 'xl/worksheets/sheet1.xml';
const DEPENDENCIES = [
  'xl/workbook.xml',
  'xl/_rels/workbook.xml.rels',
  'xl/styles.xml',
  'xl/sharedStrings.xml',
];

describe('streamSheetRows from a one-way stream', () => {
  describe.each([
    ['exceljs-report.xlsx'],
    ['sheetjs-report.xlsx'],
    ['hucre-report.xlsx'],
    ['exceljs-text.xlsx'],
    ['sheetjs-text.xlsx'],
  ])('%s', file => {
    const bytes = fixture(file);
    const sheetCount = parseExcel(bytes).sheets.length;

    it.each(Array.from({ length: sheetCount }, (_, index) => index))(
      'reads sheet %i in the file order like parseExcel',
      async sheet => {
        const expected = expectedRows(bytes, sheet);
        expect(await collect(oneWay(bytes, { sheet }))).toEqual(expected);
        expect(await collect(oneWay(bytes, { sheet }, 7))).toEqual(expected);
        expect(await collect(streamSheetRows(webStreamOf(bytes, 512), { sheet }))).toEqual(
          expected
        );
      }
    );
  });

  it.each([false, true])(
    'reads ExcelWriter output like parseExcel (sharedStrings %s)',
    async shared => {
      const bytes = writerBook(shared);
      expect(await collect(oneWay(bytes))).toEqual(expectedRows(bytes, 0));
      expect(await collect(oneWay(bytes, { sheet: 'Other' }))).toEqual(expectedRows(bytes, 1));
    }
  );

  it('reads the streaming writer output, which uses data descriptors', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([{ name: 'Big', rows: largeRows }])
    );
    const rows = await collect(oneWay(bytes, undefined, 1000));
    expect(rows).toHaveLength(largeRows.length);
    expect(rows).toEqual(expectedRows(bytes));
  });

  describe('part order', () => {
    const bytes = writerBook(true);
    const expected = expectedRows(bytes);

    it.each<[string, string[], string[]]>([
      ['the sheet before every other part', [SHEET], []],
      ['the sheet after every other part', [], [SHEET]],
      ['the parts it needs before the sheet', DEPENDENCIES, []],
      ['the workbook part last', [], ['xl/workbook.xml']],
      ['the relationships last', [], ['xl/_rels/workbook.xml.rels']],
      ['the sheet first and its workbook last', [SHEET], ['xl/workbook.xml']],
    ])('reads %s', async (_, first, last) => {
      const reordered = reorderZip(bytes, first, last);
      expect(await collect(oneWay(reordered))).toEqual(expected);
      expect(await collect(oneWay(reordered, { sheet: 'Other' }))).toEqual(expectedRows(bytes, 1));
    });

    it.each<[string, LocalZipOptions]>([
      ['stored entries', { method: 0 }],
      ['signed data descriptors', { descriptor: 'signed' }],
      ['unsigned data descriptors', { descriptor: 'unsigned' }],
      ['stored entries with data descriptors', { method: 0, descriptor: 'signed' }],
      ['ZIP64 local headers', { zip64: true }],
      ['ZIP64 data descriptors', { zip64: true, descriptor: 'signed' }],
      ['unsigned ZIP64 data descriptors', { zip64: true, descriptor: 'unsigned' }],
    ])('reads %s with the sheet first and last', async (_, options) => {
      for (const [first, last] of [
        [[SHEET], []],
        [[], [SHEET]],
      ]) {
        const reordered = reorderZip(bytes, first, last, options);
        expect(await collect(oneWay(reordered))).toEqual(expected);
      }
    });

    it.each([1, 2, 3, 5, 17, 64])(
      'gives the same rows with %i-byte chunks across descriptors',
      async chunkBytes => {
        for (const descriptor of ['signed', 'unsigned'] as const) {
          const reordered = reorderZip(bytes, [SHEET], [], { descriptor });
          expect(await collect(oneWay(reordered, undefined, chunkBytes))).toEqual(expected);
        }
      }
    );

    it('reads a streaming-writer file with its styles moved before the sheet', async () => {
      const big = await streamToBuffer(createExcelWorkbookStream([{ rows: largeRows }]));
      const reordered = reorderZip(big, DEPENDENCIES, [], { descriptor: 'signed' });
      expect(await collect(oneWay(reordered, undefined, 333))).toEqual(expectedRows(big));
    });

    it('finds the sheet by its default path when the relationships part is missing', async () => {
      const book = buildXlsx('<sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>');
      const entries = entriesOf(book).filter(([name]) => name !== 'xl/_rels/workbook.xml.rels');
      const zip = buildLocalZip([
        ...entries.filter(([name]) => name === SHEET),
        ...entries.filter(([name]) => name !== SHEET),
      ]);
      const rows = await collect(oneWay(zip));
      expect(rows.map(row => row.cells.map(cell => cell.value))).toEqual([[7]]);
    });

    it('reads dates in the 1904 system and shared formulas', async () => {
      const book = buildXlsx(
        '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row>' +
          '<row r="3"><c r="B3"><f t="shared" si="0"/><v>6</v></c><c r="C3" s="1"><v>0</v></c></row></sheetData>',
        {},
        { styles: DATE_STYLES, workbookProperties: '<workbookPr date1904="1"/>' }
      );
      const rows = await collect(oneWay(reorderZip(book, [SHEET], [], { descriptor: 'signed' })));
      expect(rows).toEqual(expectedRows(book));
      expect(rows[1].cells[2].type).toBe('date');
    });
  });

  describe('memory', () => {
    it('skips the sheets it does not read without holding them', async () => {
      const book = new ExcelWriter().createWorkbookBuffer([
        { data: largeRows, options: { name: 'Large' } },
        { data: [['small']], options: { name: 'Small' } },
      ]);
      const reordered = reorderZip(book, DEPENDENCIES);
      const rows = await collect(oneWay(reordered, { sheet: 'Small', maxTotalBytes: 64 }));
      expect(rows.map(row => row.cells[0].value)).toEqual(['small']);
    });

    it('holds the sheets that arrive before the workbook part, within maxTotalBytes', async () => {
      const book = new ExcelWriter().createWorkbookBuffer([
        { data: largeRows, options: { name: 'Large' } },
        { data: [['small']], options: { name: 'Small' } },
      ]);
      const reordered = reorderZip(book, [], ['xl/workbook.xml']);
      const error = await errorOf(oneWay(reordered, { sheet: 'Small', maxTotalBytes: 1024 }));
      expect(error.code).toBe('LIMIT_EXCEEDED');
      expect(error.limit).toBe('maxTotalBytes');
    });

    it('applies maxPartBytes to a sheet it holds', async () => {
      const book = new ExcelWriter({ sharedStrings: true }).createWorkbookBuffer([
        { data: largeRows },
      ]);
      const error = await errorOf(oneWay(reorderZip(book, [SHEET]), { maxPartBytes: 2048 }));
      expect(error.code).toBe('LIMIT_EXCEEDED');
      expect(error.limit).toBe('maxPartBytes');
    });
  });

  describe('inputs', () => {
    const bytes = writerBook(false);
    const expected = expectedRows(bytes);

    it('reads a Node.js Readable and a file stream', async () => {
      expect(await collect(streamSheetRows(Readable.from(chunksOf(bytes, 100))))).toEqual(expected);
      const directory = mkdtempSync(join(tmpdir(), 'excel-bridge-one-way-'));
      try {
        const path = join(directory, 'book.xlsx');
        writeFileSync(path, bytes);
        expect(
          await collect(streamSheetRows(createReadStream(path, { highWaterMark: 256 })))
        ).toEqual(expected);
      } finally {
        rmSync(directory, { recursive: true, force: true });
      }
    });

    it('reads a web ReadableStream such as a fetch body', async () => {
      const response = new Response(new Blob([bytes as BlobPart]));
      expect(await collect(streamSheetRows(response.body as ReadableStream<Uint8Array>))).toEqual(
        expected
      );
      expect(await collect(streamSheetRows(new Blob([bytes as BlobPart]).stream()))).toEqual(
        expected
      );
    });

    it('cancels the stream when the consumer stops early', async () => {
      const big = await streamToBuffer(createExcelWorkbookStream([{ rows: largeRows }]));
      let cancelled = false;
      const stream = webStreamOf(reorderZip(big, DEPENDENCIES), 1024, () => {
        cancelled = true;
      });
      for await (const row of streamSheetRows(stream)) {
        if (row.index === 10) break;
      }
      expect(cancelled).toBe(true);
    });

    it('stops reading once the sheet is done', async () => {
      let pulled = 0;
      const zip = reorderZip(bytes, DEPENDENCIES);
      async function* counted() {
        for await (const chunk of chunksOf(zip, 16)) {
          pulled += chunk.length;
          yield chunk;
        }
      }
      expect(await collect(streamSheetRows(counted()))).toEqual(expected);
      expect(pulled).toBeLessThan(zip.length);
    });
  });

  describe('errors', () => {
    const bytes = writerBook(false);

    it('names the sheets when the asked sheet is missing', async () => {
      const error = await errorOf(oneWay(bytes, { sheet: 'Nope' }));
      expect(error.code).toBe('INVALID_INPUT');
      expect(error.message).toBe('Sheet "Nope" is not in the workbook. Sheets: "People", "Other"');
      expect((await errorOf(oneWay(bytes, { sheet: 5 }))).code).toBe('INVALID_INPUT');
    });

    it.each<StreamSheetRowsOptions>([{ sheet: -1 }, { maxPartBytes: 0 }, { maxTotalBytes: -1 }])(
      'rejects the option %o',
      async options => {
        expect((await errorOf(oneWay(bytes, options))).code).toBe('INVALID_INPUT');
      }
    );

    it('rejects a stream that yields something other than bytes', async () => {
      async function* text() {
        yield 'PK';
      }
      const error = await errorOf(streamSheetRows(text() as unknown as AsyncIterable<Uint8Array>));
      expect(error.code).toBe('INVALID_INPUT');
    });

    it.each<[string, Uint8Array]>([
      ['text that is not a ZIP archive', strToU8('not a zip at all')],
      ['an empty stream', new Uint8Array(0)],
      ['a truncated entry', bytes.slice(0, 200)],
      ['a truncated header', bytes.slice(0, 12)],
      ['a stream that ends after a signature', bytes.slice(0, 4)],
      ['a stream that ends before the entry name', bytes.slice(0, 30)],
      [
        'garbage after an entry',
        (() => {
          const zip = buildLocalZip(entriesOf(bytes).slice(0, 1));
          const directoryOffset = new DataView(zip.buffer).getUint32(zip.length - 6, true);
          const broken = zip.slice();
          broken.fill(0x20, directoryOffset);
          return broken;
        })(),
      ],
    ])('rejects %s', async (_, input) => {
      expect((await errorOf(oneWay(input))).code).toBe('INVALID_FILE');
    });

    it('rejects a truncated data descriptor entry', async () => {
      const zip = reorderZip(bytes, [SHEET], [], { descriptor: 'signed' });
      expect((await errorOf(oneWay(zip.slice(0, 300)))).code).toBe('INVALID_FILE');
    });

    it('rejects an archive without a workbook part or without the sheet', async () => {
      const withoutWorkbook = buildLocalZip(
        entriesOf(bytes).filter(([name]) => name !== 'xl/workbook.xml')
      );
      expect((await errorOf(oneWay(withoutWorkbook))).code).toBe('INVALID_FILE');

      const withoutSheet = buildLocalZip(entriesOf(bytes).filter(([name]) => name !== SHEET));
      const error = await errorOf(oneWay(withoutSheet));
      expect(error.code).toBe('INVALID_FILE');
      expect(error.message).toContain('xl/worksheets/sheet1.xml is missing');
    });

    it('rejects encrypted entries and unsupported compression methods', async () => {
      const encrypted = buildLocalZip(entriesOf(bytes), { flags: 1 });
      expect((await errorOf(oneWay(encrypted))).code).toBe('UNSUPPORTED');

      const patched = buildLocalZip(entriesOf(bytes), { method: 0 });
      const view = new DataView(patched.buffer);
      for (let offset = 0; offset < patched.length - 4; offset++) {
        if (view.getUint32(offset, true) === 0x04034b50) view.setUint16(offset + 8, 12, true);
      }
      expect((await errorOf(oneWay(patched))).code).toBe('UNSUPPORTED');
    });

    it('rejects a malformed workbook part and corrupt deflate data', async () => {
      const malformed = buildLocalZip([
        ['xl/workbook.xml', strToU8('<workbook><sheets>')],
        ...entriesOf(bytes).filter(([name]) => name !== 'xl/workbook.xml'),
      ]);
      expect((await errorOf(oneWay(malformed))).code).toBe('INVALID_FILE');

      const corrupt = zipSync({ 'xl/workbook.xml': strToU8('<workbook/>'.repeat(50)) });
      const broken = corrupt.slice();
      broken.fill(0xff, 40, 60);
      expect((await errorOf(oneWay(broken))).code).toBe('INVALID_FILE');
    });

    it('rejects a workbook part without a workbook element', async () => {
      const zip = buildLocalZip([
        ['xl/workbook.xml', strToU8(`<other xmlns="${SPREADSHEET_NS}"/>`)],
      ]);
      expect((await errorOf(oneWay(zip))).code).toBe('INVALID_FILE');
    });

    it('wraps failures from the stream itself', async () => {
      async function* failing() {
        yield bytes.slice(0, 100);
        throw new Error('socket closed');
      }
      const error = await errorOf(streamRowsFromChunks(failing()));
      expect(error.code).toBe('INVALID_FILE');
      expect(error.message).toContain('socket closed');
    });
  });
});
