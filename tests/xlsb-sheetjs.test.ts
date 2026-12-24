import { describe, expect, it } from 'vitest';
import * as XLSX from '@e965/xlsx';
import { createXlsbBuffer, dateToExcelSerial, parseXlsb } from '../src';
import type { CellValue, ExcelData, ParsedSheet } from '../src';
import { makeRng } from './helpers/random-xml';
import type { Rng } from './helpers/random-xml';

type Comparable = [type: string, value: string | number | boolean];

const ERROR_TEXT: Record<number, string> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
};

const serial = (value: number): number => Math.round(value * 1e9) / 1e9;

const sheetjsCells = (sheet: XLSX.WorkSheet): Record<string, Comparable> => {
  const cells: Record<string, Comparable> = {};
  for (const [address, cell] of Object.entries(sheet)) {
    if (address.startsWith('!')) continue;
    const { t, v } = cell as XLSX.CellObject;
    if (t === 'z' || v === undefined) continue;
    cells[address] =
      t === 'e'
        ? ['error', ERROR_TEXT[v as number]]
        : t === 'n'
          ? ['number', serial(v as number)]
          : t === 'b'
            ? ['boolean', v as boolean]
            : ['string', String(v)];
  }
  return cells;
};

const ourCells = (sheet: ParsedSheet): Record<string, Comparable> => {
  const cells: Record<string, Comparable> = {};
  for (const row of sheet.data) {
    for (const cell of row ?? []) {
      if (cell.type === 'empty') continue;
      cells[cell.coordinate] =
        cell.type === 'date'
          ? ['number', serial(dateToExcelSerial(cell.value))]
          : cell.type === 'number'
            ? ['number', serial(cell.value)]
            : [cell.type, cell.value];
    }
  }
  return cells;
};

const expectedCell = (value: CellValue): Comparable | undefined => {
  if (value === null || value === undefined) return undefined;
  if (value instanceof Date) return ['number', serial(dateToExcelSerial(value))];
  if (typeof value === 'number') return ['number', serial(value)];
  if (typeof value === 'boolean') return ['boolean', value];
  if (typeof value === 'string') return ['string', value];
  if ('error' in value && value.error) return ['error', value.error];
  if ('richText' in value && value.richText) {
    return ['string', value.richText.map(run => run.text).join('')];
  }
  if ('text' in value && value.text !== undefined) return ['string', value.text];
  return 'formula' in value ? expectedCell(value.result as CellValue) : undefined;
};

const expectedCells = (data: CellValue[][]): Record<string, Comparable> => {
  const cells: Record<string, Comparable> = {};
  data.forEach((row, rowIndex) =>
    row.forEach((value, columnIndex) => {
      const expected = expectedCell(value);
      if (expected) cells[XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })] = expected;
    })
  );
  return cells;
};

const randomText = (rng: Rng): string =>
  Array.from({ length: rng.int(0, 12) }, () =>
    rng.pick(['a', 'Z', ' ', 'ñ', 'ж', '日', '😀', '\t', '\n', '"', '<', '&', '0', '='])
  ).join('');

const randomValue = (rng: Rng): CellValue => {
  switch (rng.int(0, 9)) {
    case 0:
      return null;
    case 1:
      return rng.int(-1_000_000, 1_000_000);
    case 2:
      return rng.pick([2 ** 29 - 1, -(2 ** 29), 2 ** 29, -(2 ** 29) - 1, 0, 1e300, -1e-300]);
    case 3:
      return (rng.next() - 0.5) * 10 ** rng.int(-5, 12);
    case 4:
      return rng.chance(0.5);
    case 5:
      return { error: rng.pick(Object.values(ERROR_TEXT)) as '#N/A' };
    case 6:
      return new Date(
        rng.int(1950, 2050),
        rng.int(0, 11),
        rng.int(1, 28),
        rng.int(0, 23),
        rng.int(0, 59)
      );
    case 7:
      return { formula: 'A1', result: rng.int(0, 9) };
    default:
      return randomText(rng);
  }
};

const randomGrid = (rng: Rng): CellValue[][] =>
  Array.from({ length: rng.int(1, 25) }, () =>
    Array.from({ length: rng.int(0, 12) }, () => randomValue(rng))
  );

const sheetjsRead = (bytes: Uint8Array) =>
  XLSX.read(bytes, { type: 'buffer', cellStyles: true, cellNF: true });

describe('.xlsb written by excel-bridge, read by SheetJS 0.20.3', () => {
  const sheets: ExcelData[] = [
    {
      data: [
        ['Text', 'Number', 'Date', 'Flag', 'Error'],
        ['tea', 2.5, new Date(2024, 0, 15, 9, 30), true, { error: '#VALUE!' }],
        [
          { text: '=literal' },
          -1234.5,
          new Date(1900, 1, 27),
          false,
          { formula: 'X', result: 'kept' },
        ],
        [{ richText: [{ text: 'a', bold: true }, { text: 'b' }] }, 2 ** 31, null, 1e-7],
      ],
      styles: {
        '1-1': { numberFormat: '#,##0.000' },
        '1-2': { numberFormat: 'dd/mm/yyyy hh:mm' },
        '2-1': { numberFormat: '0.00', bold: true },
      },
      mergeCells: ['A6:C7'],
      options: {
        name: 'Values',
        columnWidths: [20, 12.5],
        hiddenColumns: [3],
        rowHeights: { 1: 25.5 },
        hiddenRows: [2],
      },
    },
    { data: [['hidden']], options: { name: 'Hidden', state: 'hidden' } },
    { data: [['very']], options: { name: 'Very', state: 'veryHidden' } },
  ];
  const bytes = createXlsbBuffer(sheets);
  const workbook = sheetjsRead(bytes);

  it('gives SheetJS the same sheets, states and cell values', () => {
    expect(workbook.SheetNames).toEqual(['Values', 'Hidden', 'Very']);
    expect(workbook.Workbook?.Sheets?.map(sheet => sheet.Hidden)).toEqual([0, 1, 2]);
    sheets.forEach((sheet, index) => {
      expect(sheetjsCells(workbook.Sheets[workbook.SheetNames[index]])).toEqual(
        expectedCells(sheet.data)
      );
    });
  });

  it('gives SheetJS the same number formats, merges, widths and rows', () => {
    const sheet = workbook.Sheets.Values;
    expect(sheet.B2.z).toBe('#,##0.000');
    expect(sheet.C2.z).toBe('dd/mm/yyyy hh:mm');
    expect(sheet.C3.z).toBe('m/d/yy');
    expect(sheet.B3.z).toBe('0.00');
    expect(sheet['!merges']).toEqual([{ s: { r: 5, c: 0 }, e: { r: 6, c: 2 } }]);
    expect(sheet['!cols']?.map(column => column && [column.width, column.hidden])).toEqual([
      [20, false],
      [12.5, false],
      undefined,
      [9.140625, true],
    ]);
    expect(sheet['!rows']?.[1]?.hpt).toBe(25.5);
    expect(sheet['!rows']?.[2]?.hidden).toBe(true);
  });

  it.each([1, 2, 3, 4, 5, 6, 7, 8])('gives SheetJS the same values for random grid %i', seed => {
    const rng = makeRng(seed * 7919);
    const grids = Array.from({ length: rng.int(1, 3) }, () => randomGrid(rng));
    const written = createXlsbBuffer(grids.map(data => ({ data })));
    const read = sheetjsRead(written);
    grids.forEach((data, index) => {
      expect(sheetjsCells(read.Sheets[read.SheetNames[index]])).toEqual(expectedCells(data));
      expect(ourCells(parseXlsb(written).sheets[index])).toEqual(expectedCells(data));
    });
  });
});

describe('.xlsb written by SheetJS 0.20.3, read by excel-bridge', () => {
  const build = () => {
    const sheet = XLSX.utils.aoa_to_sheet([
      ['Item', 'Price', 'When', 'Ok', 'Error'],
      ['tea', 2.5, new Date(2024, 0, 15, 9, 30), true, { t: 'e', v: 0x2a }],
      ['cake', -1234.5, new Date(2023, 11, 31), false, { t: 'e', v: 0x07 }],
      [null, 2 ** 40, 0.125, 'ñandú 日本 😀', 42],
    ]);
    sheet.B2.z = '#,##0.000';
    sheet.E4.z = '0.0%';
    sheet['!merges'] = [XLSX.utils.decode_range('A6:B7')];
    sheet['!cols'] = [{ width: 20 }, { width: 12.5, hidden: true }];
    sheet['!rows'] = [{ hpt: 30 }, undefined as unknown as XLSX.RowInfo, { hidden: true }];
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, 'Data');
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['h']]), 'Hidden');
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([[1]]), 'Very hidden');
    book.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 1 }, { Hidden: 2 }] };
    return book;
  };

  it.each([
    ['inline strings', false],
    ['shared strings', true],
  ])('reads the same values as SheetJS from its .xlsb with %s', (_, bookSST) => {
    const bytes = XLSX.write(build(), { type: 'buffer', bookType: 'xlsb', bookSST });
    const theirs = sheetjsRead(bytes);
    const ours = parseXlsb(bytes);
    expect(ours.sheets.map(sheet => [sheet.name, sheet.state])).toEqual([
      ['Data', undefined],
      ['Hidden', 'hidden'],
      ['Very hidden', 'veryHidden'],
    ]);
    ours.sheets.forEach((sheet, index) => {
      expect(ourCells(sheet)).toEqual(sheetjsCells(theirs.Sheets[theirs.SheetNames[index]]));
    });
    const data = ours.sheets[0];
    expect(data.data[1][2].type).toBe('date');
    expect(data.styles?.['1-1']).toEqual({ numberFormat: '#,##0.000' });
    expect(data.styles?.['3-4']).toEqual({ numberFormat: '0.0%' });
    expect(data.mergeCells).toEqual(['A6:B7']);
    expect(data.columnWidths).toEqual(theirs.Sheets.Data['!cols']?.map(column => column.width));
    expect(data.hiddenColumns).toEqual([1]);
    expect(data.rowHeights).toEqual({ 0: 30 });
    expect(data.hiddenRows).toEqual([2]);
  });

  it.each([11, 12, 13, 14, 15, 16])('reads the same values as SheetJS for random grid %i', seed => {
    const rng = makeRng(seed * 104729);
    const book = XLSX.utils.book_new();
    const grid = randomGrid(rng).map(row =>
      row.map(value =>
        value && typeof value === 'object' && !(value instanceof Date)
          ? 'error' in value
            ? {
                t: 'e',
                v: Number(
                  Object.keys(ERROR_TEXT).find(code => ERROR_TEXT[Number(code)] === value.error)
                ),
              }
            : (value as { result: number }).result
          : value
      )
    );
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(grid), 'Random');
    const bytes = XLSX.write(book, { type: 'buffer', bookType: 'xlsb', bookSST: rng.chance(0.5) });
    expect(ourCells(parseXlsb(bytes).sheets[0])).toEqual(
      sheetjsCells(sheetjsRead(bytes).Sheets.Random)
    );
  });
});
