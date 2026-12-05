import { describe, expect, it } from 'vitest';
import {
  ExcelReader,
  ExcelWriter,
  createExcelFileBuffer,
  csvToRows,
  isExcelBridgeError,
  parseExcel,
  sheetToCsv,
} from '../src';
import type { CellValue, ParsedSheet } from '../src';

const sheetOf = (data: CellValue[][]): ParsedSheet =>
  new ExcelReader().parseFromBuffer(new ExcelWriter().createWorkbookBuffer([{ data }])).sheets[0];

const codeOf = (action: () => unknown): string | undefined => {
  try {
    action();
  } catch (error) {
    return isExcelBridgeError(error) ? error.code : 'not an ExcelBridgeError';
  }
  return undefined;
};

describe('sheetToCsv', () => {
  it('writes every value type with CRLF between records', () => {
    const sheet = sheetOf([
      ['text', 1.5, true, false],
      [new Date(2024, 0, 2), new Date(2024, 0, 2, 13, 4, 5), { error: '#N/A' }, null],
    ]);
    expect(sheetToCsv(sheet)).toBe('text,1.5,TRUE,FALSE\r\n2024-01-02,2024-01-02T13:04:05,#N/A,');
  });

  it('quotes fields with the delimiter, quotes or line breaks, and doubles quotes', () => {
    const sheet = sheetOf([['a,b', 'say "hi"', 'two\nlines', 'plain']]);
    expect(sheetToCsv(sheet)).toBe('"a,b","say ""hi""","two\nlines",plain');
  });

  it('honours delimiter, lineEnding and bom', () => {
    const sheet = sheetOf([
      ['a;b', 'c'],
      ['d', 'e'],
    ]);
    expect(sheetToCsv(sheet, { delimiter: ';', lineEnding: '\n', bom: true })).toBe(
      '﻿"a;b";c\nd;e'
    );
  });

  it('pads short rows and writes missing rows as empty records', () => {
    const sheet = sheetOf([['a', 'b', 'c'], [], ['d']]);
    expect(sheetToCsv(sheet)).toBe('a,b,c\r\n,,\r\nd,,');
  });

  it('writes the cached result of a formula', () => {
    const sheet = sheetOf([[2, { formula: 'A1*2', result: 4 }]]);
    expect(sheetToCsv(sheet)).toBe('2,4');
  });

  it('prefixes text that starts like a formula only with escapeFormulas', () => {
    const sheet = sheetOf([['=1+1', '+1', '-1', '@SUM(A1)', '\tx', '\rx', 'safe', -1]]);
    expect(sheetToCsv(sheet)).toBe('=1+1,+1,-1,@SUM(A1),\tx,"\rx",safe,-1');
    expect(sheetToCsv(sheet, { escapeFormulas: true })).toBe(
      "'=1+1,'+1,'-1,'@SUM(A1),'\tx,\"'\rx\",safe,-1"
    );
  });

  it('rejects a delimiter that is not one safe character', () => {
    const sheet = sheetOf([['a']]);
    expect(codeOf(() => sheetToCsv(sheet, { delimiter: '' }))).toBe('INVALID_INPUT');
    expect(codeOf(() => sheetToCsv(sheet, { delimiter: '"' }))).toBe('INVALID_INPUT');
    expect(codeOf(() => sheetToCsv(sheet, { delimiter: '\n' }))).toBe('INVALID_INPUT');
  });
});

describe('csvToRows', () => {
  it('reads plain records with CRLF or LF and ignores one trailing line break', () => {
    expect(csvToRows('a,b\r\nc,d\r\n')).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
    expect(csvToRows('a,b\nc,d')).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ]);
  });

  it('reads quoted fields with delimiters, escaped quotes and embedded line breaks', () => {
    expect(csvToRows('"a,b","say ""hi""","two\r\nlines"\r\nx')).toEqual([
      ['a,b', 'say "hi"', 'two\r\nlines'],
      ['x'],
    ]);
  });

  it('keeps empty fields, empty lines and a trailing delimiter', () => {
    expect(csvToRows('a,,c\n\n,\nz,')).toEqual([['a', '', 'c'], [''], ['', ''], ['z', '']]);
  });

  it('returns no rows for empty text and strips a BOM', () => {
    expect(csvToRows('')).toEqual([]);
    expect(csvToRows('﻿a')).toEqual([['a']]);
  });

  it('uses another delimiter', () => {
    expect(csvToRows('a;"b;c"\td', { delimiter: ';' })).toEqual([['a', 'b;c\td']]);
    expect(csvToRows('a\tb', { delimiter: '\t' })).toEqual([['a', 'b']]);
  });

  it('types numbers, booleans and empty fields with dynamicTyping', () => {
    expect(
      csvToRows('1,-2.5,1e3,TRUE,false,,00123,0.5,+1,1.,12345678901234567890,abc', {
        dynamicTyping: true,
      })
    ).toEqual([
      [1, -2.5, 1000, true, false, null, '00123', 0.5, '+1', '1.', '12345678901234567890', 'abc'],
    ]);
  });

  it('leaves everything as text without dynamicTyping', () => {
    expect(csvToRows('1,TRUE,')).toEqual([['1', 'TRUE', '']]);
  });

  it('throws INVALID_FILE for a quote that never closes', () => {
    expect(codeOf(() => csvToRows('a\n"b,c'))).toBe('INVALID_FILE');
  });

  it('round-trips through sheetToCsv and the writer', () => {
    const rows: CellValue[][] = [
      ['name', 'note', 'qty'],
      ['Ana', 'likes "quotes", commas', 3],
      ['Ben', 'line\nbreak', 0.25],
    ];
    const csv = sheetToCsv(parseExcel(createExcelFileBuffer(rows)).sheets[0]);
    expect(csvToRows(csv, { dynamicTyping: true })).toEqual(rows);
  });
});

describe('CSV edge cases', () => {
  it('keeps non-finite and unsafe integer-valued numbers as text with dynamicTyping', () => {
    expect(csvToRows('1e309,9007199254740993e0,1e20,0.5,12', { dynamicTyping: true })).toEqual([
      ['1e309', '9007199254740993e0', '1e20', 0.5, 12],
    ]);
  });

  it('quotes an empty record of a one-column sheet so it survives a round trip', () => {
    const sheet = parseExcel(new ExcelWriter().createWorkbookBuffer([{ data: [['a'], ['']] }]))
      .sheets[0];
    const csv = sheetToCsv(sheet);

    expect(csv).toBe('a\r\n""');
    expect(csvToRows(csv)).toEqual([['a'], ['']]);
  });
});
