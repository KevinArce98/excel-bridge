import { describe, expect, it } from 'vitest';
import * as XLSX from '@e965/xlsx';
import { createOdsBuffer, note, parseOds, readNotes } from '../src';
import type { ExcelData } from '../src';

const sheets: ExcelData[] = [
  {
    data: [
      ['Item', 'Qty', 'Price', 'Sold on', 'In stock', 'Total'],
      ['Apple  pie', 3, 1.5, new Date(2024, 0, 15), true, { formula: 'B2*C2', result: 4.5 }],
      ['Pear', 2, 0.25, new Date(2024, 1, 29, 10, 30), false, { formula: 'B3*C3', result: 0.5 }],
      [
        'Sum',
        { formula: 'SUM(B2:B3)', result: 5 },
        null,
        null,
        null,
        { formula: 'SUM(F2:F3)', result: 5 },
      ],
      ['Cross', { formula: 'Second!A1*2', result: 84 }, 'a;b', '', { error: '#N/A' }],
      [],
      ['Merged'],
    ],
    styles: {
      '0-0': { bold: true, background: '#DDEEFF' },
      '1-2': { numberFormat: '#,##0.00' },
      '2-2': { numberFormat: '0.00%' },
      '1-3': { numberFormat: 'yyyy-mm-dd' },
    },
    mergeCells: ['A7:C8'],
    notes: [note('A1', 'Header note', { author: 'Ann' })],
    options: { name: 'Data', columnWidths: [20] },
  },
  { data: [[42]], options: { name: 'Second' } },
  { data: [['secret']], options: { name: 'Hidden', state: 'hidden' } },
];

describe('SheetJS 0.20.3 reads what createOdsBuffer writes', () => {
  const workbook = XLSX.read(createOdsBuffer(sheets), { cellFormula: true, cellNF: true });
  const data = workbook.Sheets.Data;

  it('reads the sheets in order', () => {
    expect(workbook.SheetNames).toEqual(['Data', 'Second', 'Hidden']);
  });

  it('reads the values', () => {
    expect(
      XLSX.utils.sheet_to_json(data, { header: 1, raw: true, defval: null }).slice(0, 5)
    ).toEqual([
      ['Item', 'Qty', 'Price', 'Sold on', 'In stock', 'Total'],
      ['Apple  pie', 3, 1.5, new Date(2024, 0, 15), true, 4.5],
      ['Pear', 2, 0.25, new Date(2024, 1, 29, 10, 30), false, 0.5],
      ['Sum', 5, null, null, null, 5],
      ['Cross', 84, 'a;b', '', null, null],
    ]);
    expect(data.E5).toMatchObject({ t: 'e', w: '#N/A' });
  });

  it('reads the formulas on the same sheet in A1 syntax', () => {
    expect([data.F2.f, data.B4.f, data.F4.f]).toEqual(['B2*C2', 'SUM(B2:B3)', 'SUM(F2:F3)']);
    expect(data.B5.f).toContain('Second');
  });

  it('reads the number formats, the merge and the note', () => {
    expect([data.C2.z, data.C3.z, data.D2.z]).toEqual(['#,##0.00', '0.00%', 'yyyy"-"mm"-"dd']);
    expect(data['!merges']?.map(range => XLSX.utils.encode_range(range))).toEqual(['A7:C8']);
    expect(data.A1.c?.[0]).toMatchObject({ a: 'Ann', t: 'Header note' });
  });
});

describe('parseOds reads what SheetJS 0.20.3 writes', () => {
  const sheet = XLSX.utils.aoa_to_sheet(
    [
      ['Name', 'Qty', 'When', 'Ok', 'Formula'],
      ['a  b', 3, new Date(2024, 0, 15), true, null],
      [' lead', 2.5, new Date(2024, 1, 29, 10, 30), false, null],
      ['line\nbreak', -1, 'text', '', null],
      [],
      ['merged'],
    ],
    { cellDates: true }
  );
  sheet.E2 = { t: 'n', v: 5.5, f: 'B2+B3' };
  sheet.E3 = { t: 'n', v: 42, f: 'SUM(Other!A1:A2)' };
  sheet.E4 = { t: 's', v: 'big', f: 'IF(B2>1,"big","small")' };
  sheet['!merges'] = [XLSX.utils.decode_range('A6:B7')];
  sheet['!ref'] = 'A1:E7';
  sheet.A1.c = [{ a: 'Me', t: 'comment text' }];
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Data');
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([[40], [2]]), 'Other');
  const bytes = new Uint8Array(XLSX.write(book, { bookType: 'ods', type: 'array' }));
  const workbook = parseOds(bytes, { notes: readNotes() });
  const [data, other] = workbook.sheets;

  it('reads the sheets and values', () => {
    expect(workbook.sheets.map(entry => entry.name)).toEqual(['Data', 'Other']);
    expect(data.data.slice(0, 4).map(row => row.slice(0, 4).map(cell => cell.value))).toEqual([
      ['Name', 'Qty', 'When', 'Ok'],
      ['a  b', 3, new Date(2024, 0, 15), true],
      [' lead', 2.5, new Date(2024, 1, 29, 10, 30), false],
      ['line\nbreak', -1, 'text', ''],
    ]);
    expect(other.data.map(row => row[0].value)).toEqual([40, 2]);
  });

  it('reads the formulas, including the sheet references SheetJS writes', () => {
    expect([2, 3, 4].map(row => data.data[row - 1][4])).toEqual([
      expect.objectContaining({ type: 'number', value: 5.5, formula: 'B2+B3' }),
      expect.objectContaining({ type: 'number', value: 42, formula: 'SUM(Other!A1:A2)' }),
      expect.objectContaining({ type: 'string', value: 'big', formula: 'IF(B2>1,"big","small")' }),
    ]);
  });

  it('reads the merge and the comment', () => {
    expect(data.mergeCells).toEqual(['A6:B7']);
    expect(data.notes).toEqual([{ cell: 'A1', text: 'comment text', visible: true }]);
  });
});
