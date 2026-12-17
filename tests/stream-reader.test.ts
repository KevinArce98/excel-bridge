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
import { bytesSource } from '../src/reader/zip-source';
import { streamRowsFromSource } from '../src/reader/stream';
import { fixture } from './helpers/read';
import { DATE_STYLES, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';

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

describe('streamSheetRows', () => {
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
      'reads sheet %i like parseExcel',
      async sheet => {
        expect(await collect(streamSheetRows(bytes, { sheet }))).toEqual(
          expectedRows(bytes, sheet)
        );
      }
    );
  });

  it.each([false, true])(
    'reads ExcelWriter output like parseExcel (sharedStrings %s)',
    async shared => {
      const bytes = writerBook(shared);
      expect(await collect(streamSheetRows(bytes))).toEqual(expectedRows(bytes, 0));
      expect(await collect(streamSheetRows(bytes, { sheet: 'Other' }))).toEqual(
        expectedRows(bytes, 1)
      );
    }
  );

  it('reads the streaming writer output like parseExcel', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([{ name: 'Big', rows: largeRows }])
    );
    const rows = await collect(streamSheetRows(bytes));
    expect(rows).toHaveLength(largeRows.length);
    expect(rows).toEqual(expectedRows(bytes));
  });

  it.each([1, 2, 3, 5, 7, 64])('gives the same rows with %i-byte chunks', async chunkBytes => {
    const bytes = writerBook(true);
    expect(await collect(streamRowsFromSource(bytesSource(bytes, chunkBytes)))).toEqual(
      expectedRows(bytes)
    );
  });

  it('reads a Blob and an ArrayBuffer', async () => {
    const bytes = writerBook(false);
    const expected = expectedRows(bytes);
    expect(await collect(streamSheetRows(new Blob([bytes as BlobPart])))).toEqual(expected);
    expect(await collect(streamSheetRows(bytes.slice().buffer))).toEqual(expected);
  });

  it('resolves shared formulas and dates in the 1904 system', async () => {
    const bytes = buildXlsx(
      '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row>' +
        '<row r="3"><c r="B3"><f t="shared" si="0"/><v>6</v></c><c r="C3" s="1"><v>0</v></c></row></sheetData>',
      {},
      { styles: DATE_STYLES, workbookProperties: '<workbookPr date1904="1"/>' }
    );
    const rows = await collect(streamSheetRows(bytes));
    expect(rows).toEqual(expectedRows(bytes));
    expect(rows[1].cells[1].formula).toBe('A3*2');
    expect(rows[1].cells[2].type).toBe('date');
  });

  it('reads prefixed elements, comments, CDATA and markup-like text', async () => {
    const sheet = `<?xml version="1.0"?><!-- <row r="9"> --><x:worksheet xmlns:x="${SPREADSHEET_NS}"><x:sheetData>
      <x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t><![CDATA[</x:row> <x:row>]]></x:t></x:is></x:c></x:row>
      <!-- </x:sheetData> -->
      <x:row r="2" spans="1:2"><x:c r="B2" t="str" note="a>b"><x:v>a &lt;b&gt;</x:v></x:c></x:row>
      <x:row r="3"/>
    </x:sheetData><x:rowBreaks count="1"><x:brk id="1"/></x:rowBreaks></x:worksheet>`;
    const bytes = buildXlsx('', { 'xl/worksheets/sheet1.xml': strToU8(sheet) });
    const rows = await collect(streamSheetRows(bytes));
    expect(rows.map(row => row.cells.map(cell => cell.value))).toEqual([
      ['</x:row> <x:row>'],
      [null, 'a <b>'],
    ]);
    expect(rows).toEqual(expectedRows(bytes));
    for (const chunkBytes of [1, 2, 3]) {
      expect(await collect(streamRowsFromSource(bytesSource(bytes, chunkBytes)))).toEqual(rows);
    }
  });

  it('yields nothing for an empty sheet', async () => {
    expect(await collect(streamSheetRows(buildXlsx('<sheetData/>')))).toEqual([]);
    expect(await collect(streamSheetRows(buildXlsx('<sheetData></sheetData>')))).toEqual([]);
  });

  it('stops cleanly when the consumer breaks early', async () => {
    const bytes = await streamToBuffer(createExcelWorkbookStream([{ rows: largeRows }]));
    const blob = new Blob([bytes as BlobPart]);
    let seen = 0;
    for await (const row of streamSheetRows(blob)) {
      seen = row.index;
      if (seen === 10) break;
    }
    expect(seen).toBe(10);
  });

  describe('errors', () => {
    const bytes = writerBook(false);

    it('names the sheets when the asked sheet is missing', async () => {
      const byName = await errorOf(streamSheetRows(bytes, { sheet: 'Nope' }));
      expect(byName.code).toBe('INVALID_INPUT');
      expect(byName.message).toBe('Sheet "Nope" is not in the workbook. Sheets: "People", "Other"');
      expect((await errorOf(streamSheetRows(bytes, { sheet: 2 }))).code).toBe('INVALID_INPUT');
    });

    it.each<StreamSheetRowsOptions>([{ sheet: -1 }, { sheet: 1.5 }, { maxPartBytes: 0 }])(
      'rejects the option %o',
      async options => {
        expect((await errorOf(streamSheetRows(bytes, options))).code).toBe('INVALID_INPUT');
      }
    );

    it('rejects input that is not bytes', async () => {
      const error = await errorOf(streamSheetRows('file.xlsx' as unknown as Uint8Array));
      expect(error.code).toBe('INVALID_INPUT');
    });

    it('rejects a file that is not a ZIP archive', async () => {
      expect((await errorOf(streamSheetRows(strToU8('not a zip')))).code).toBe('INVALID_FILE');
    });

    it('rejects a missing worksheet part', async () => {
      const book = buildXlsx('<sheetData/>');
      const broken = zipSync({
        'xl/workbook.xml': strToU8(
          `<workbook xmlns="${SPREADSHEET_NS}"><sheets><sheet name="S" sheetId="4"/></sheets></workbook>`
        ),
      });
      expect((await errorOf(streamSheetRows(broken))).code).toBe('INVALID_FILE');
      expect(await collect(streamSheetRows(book))).toEqual([]);
    });

    it('applies maxPartBytes to whole parts and to one buffered row', async () => {
      const small = await errorOf(streamSheetRows(bytes, { maxPartBytes: 64 }));
      expect(small.code).toBe('LIMIT_EXCEEDED');
      expect(small.limit).toBe('maxPartBytes');

      const wideRow = buildXlsx(
        `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${'y'.repeat(5000)}</t></is></c></row></sheetData>`
      );
      const wide = await errorOf(
        streamRowsFromSource(bytesSource(wideRow, 256), { maxPartBytes: 2000 })
      );
      expect(wide.code).toBe('LIMIT_EXCEEDED');
      expect(wide.limit).toBe('maxPartBytes');
    });

    it('rejects an unsupported compression method', async () => {
      const book = buildXlsx('<sheetData/>');
      const patched = book.slice();
      const view = new DataView(patched.buffer);
      for (let offset = 0; offset < patched.length - 4; offset++) {
        if (view.getUint32(offset, true) === 0x02014b50) view.setUint16(offset + 10, 12, true);
      }
      expect((await errorOf(streamSheetRows(patched))).code).toBe('UNSUPPORTED');
    });

    it('rejects a sheet whose row is never closed', async () => {
      const broken = buildXlsx('<sheetData><row r="1"><c r="A1"><v>1</v></c>');
      expect((await errorOf(streamSheetRows(broken))).code).toBe('INVALID_FILE');
    });

    it('rejects corrupt deflate data', async () => {
      const book = zipSync({ 'xl/workbook.xml': strToU8('<workbook/>'.repeat(50)) });
      const corrupt = book.slice();
      corrupt.fill(0xff, 40, 60);
      expect((await errorOf(streamSheetRows(corrupt))).code).toBe('INVALID_FILE');
    });
  });
});
