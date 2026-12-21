import { afterEach, describe, expect, it } from 'vitest';
import {
  ExcelReader,
  ExcelWriter,
  Workbook,
  XLSX_CONTENT_TYPE,
  createExcelWorkbookStream,
  downloadXlsx,
  parseExcel,
  streamSheetRows,
  streamToBuffer,
} from '../../src';
import type { StreamedRow } from '../../src';
import { createWorkbookInWorker, parseExcelInWorker, terminateExcelWorker } from '../../src/worker';

const writeReport = () =>
  new ExcelWriter().createWorkbookBuffer([
    {
      data: [
        ['item', 'qty', 'when'],
        ['pen', 2, new Date(2024, 0, 15)],
        ['=not a formula', { formula: 'B2*2', result: 4 }, null],
      ],
      styles: { '0-0': { bold: true, background: '#22C55E' } },
      options: { name: 'Stock', freezePane: { row: 1 } },
    },
  ]);

const captureNextDownload = () =>
  new Promise<HTMLAnchorElement>(resolve => {
    const onClick = (event: MouseEvent) => {
      const link = event.target;
      if (link instanceof HTMLAnchorElement && link.download) {
        event.preventDefault();
        document.removeEventListener('click', onClick, true);
        resolve(link);
      }
    };
    document.addEventListener('click', onClick, true);
  });

describe('excel-bridge in a real browser', () => {
  afterEach(() => {
    document.body.innerHTML = '';
  });

  it('runs in a DOM', () => {
    expect(typeof window).toBe('object');
    expect(typeof document.createElement).toBe('function');
  });

  it('writes with the streaming writer and reads back with parseExcel', async () => {
    const rows = Array.from({ length: 5_000 }, (_, i) => [`Row ${i}`, i]);
    const bytes = await streamToBuffer(createExcelWorkbookStream([{ name: 'Stream', rows }]));
    const [sheet] = parseExcel(bytes).sheets;

    expect(sheet.name).toBe('Stream');
    expect(sheet.data[4_999].map(cell => cell.value)).toEqual(['Row 4999', 4_999]);
  });

  it('writes with ExcelWriter and reads back with parseExcel', () => {
    const bytes = writeReport();
    expect(bytes).toBeInstanceOf(Uint8Array);

    const [sheet] = parseExcel(bytes).sheets;
    expect(sheet.name).toBe('Stock');
    expect(sheet.data[1][0].value).toBe('pen');
    expect(sheet.data[1][1].value).toBe(2);
    expect(sheet.data[1][2].value).toEqual(new Date(2024, 0, 15));
    expect(sheet.data[2][0].value).toBe('=not a formula');
    expect(sheet.data[2][1].formula).toBe('B2*2');
    expect(sheet.freezePane).toEqual({ row: 1 });
    expect(sheet.styles['0-0']).toMatchObject({ bold: true });
  });

  it('reads a File with ExcelReader.parseFromFile', async () => {
    const file = new File([writeReport() as BlobPart], 'report.xlsx', { type: XLSX_CONTENT_TYPE });
    const workbook = await new ExcelReader().parseFromFile(file);
    expect(workbook.sheets[0].data[0][0].value).toBe('item');
  });

  it('streams the rows of a File with streamSheetRows', async () => {
    const file = new File([writeReport() as BlobPart], 'report.xlsx', { type: XLSX_CONTENT_TYPE });
    const rows: StreamedRow[] = [];
    for await (const row of streamSheetRows(file)) rows.push(row);
    expect(rows).toEqual(
      parseExcel(writeReport())
        .sheets[0].data.map((cells, index) => ({ index, cells }))
        .filter(row => row.cells !== undefined)
    );
  });

  it('streams the rows of a File read as a one-way ReadableStream', async () => {
    const file = new File([writeReport() as BlobPart], 'report.xlsx', { type: XLSX_CONTENT_TYPE });
    const rows: StreamedRow[] = [];
    for await (const row of streamSheetRows(file.stream())) rows.push(row);
    expect(rows).toEqual(
      parseExcel(writeReport())
        .sheets[0].data.map((cells, index) => ({ index, cells }))
        .filter(row => row.cells !== undefined)
    );
  });

  it('writes and reads in a Web Worker started from the inline source', async () => {
    const bytes = await createWorkbookInWorker(
      [
        {
          data: [
            ['item', 'qty'],
            ['pen', 2],
          ],
          options: { name: 'Stock' },
        },
      ],
      { fallback: false }
    );
    expect(bytes).toBeInstanceOf(Uint8Array);

    const file = new File([bytes as BlobPart], 'report.xlsx', { type: XLSX_CONTENT_TYPE });
    const fromFile = await parseExcelInWorker(file, { fallback: false });
    expect(fromFile.sheets[0].name).toBe('Stock');
    expect(fromFile.sheets[0].data[1][1].value).toBe(2);

    const copy = bytes.slice();
    const fromBytes = await parseExcelInWorker(copy, { fallback: false, transfer: true });
    expect(fromBytes).toEqual(parseExcel(bytes));
    expect(copy.byteLength).toBe(0);

    const report = await parseExcelInWorker(writeReport(), { fallback: false });
    expect(report.sheets[0].data[1][2].value).toEqual(new Date(2024, 0, 15));
    terminateExcelWorker();
  });

  it('round trips a Workbook through a Blob', async () => {
    const workbook = Workbook.fromBuffer(writeReport());
    workbook.setCellValue('Stock', 1, 1, 5);
    const blob = workbook.toBlob();
    expect(blob.type).toBe(XLSX_CONTENT_TYPE);

    const reloaded = await Workbook.fromFile(new File([blob], 'edited.xlsx'));
    expect(reloaded.getCellValue('Stock', 1, 1)).toBe(5);
    expect(reloaded.getCellValue('Stock', 1, 0)).toBe('pen');
  });

  it('downloads a file through a real anchor and object URL', async () => {
    const download = captureNextDownload();
    downloadXlsx(writeReport(), 'report');
    const link = await download;

    expect(link.download).toBe('report.xlsx');
    expect(link.href).toMatch(/^blob:/);
    expect(document.body.contains(link)).toBe(false);

    const response = await fetch(link.href);
    const blob = await response.blob();
    expect(blob.type).toBe(XLSX_CONTENT_TYPE);
    const [sheet] = parseExcel(new Uint8Array(await blob.arrayBuffer())).sheets;
    expect(sheet.data[1][0].value).toBe('pen');
  });
});
