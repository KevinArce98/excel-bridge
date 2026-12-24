import { afterEach, describe, expect, it, vi } from 'vitest';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import * as XLSX from '@e965/xlsx';
import * as EB from '../src/sheetjs';
import {
  XLS_CONTENT_TYPE,
  createXls,
  createXlsBuffer,
  dateToExcelSerial,
  definedNames,
  isExcelBridgeError,
  parseXls,
} from '../src';
import type { CellStyle, CellValue, ExcelData, ParsedSheet } from '../src';
import { DEFAULT_READER_LIMITS } from '../src/core/reader-limits';
import { readWorkbookStream } from '../src/xls/cfb';
import { compoundFile } from '../src/xls/cfb-write';
import { CLASS, ptg, readU16, readU32, streamRecords } from './helpers/xls';
import type { StreamRecord } from './helpers/xls';

const TYPE = {
  FORMULA: 0x0006,
  NAME: 0x0018,
  SELECTION: 0x001d,
  FONT: 0x0031,
  PANE: 0x0041,
  COLINFO: 0x007d,
  GUTS: 0x0080,
  PALETTE: 0x0092,
  XF: 0x00e0,
  MERGEDCELLS: 0x00e5,
  SST: 0x00fc,
  LABELSST: 0x00fd,
  EXTSST: 0x00ff,
  CONTINUE: 0x003c,
  BLANK: 0x0201,
  NUMBER: 0x0203,
  BOOLERR: 0x0205,
  STRING: 0x0207,
  ROW: 0x0208,
  WINDOW2: 0x023e,
  RK: 0x027e,
  FORMAT: 0x041e,
  BOUNDSHEET: 0x0085,
  WINDOW1: 0x003d,
  SUPBOOK: 0x01ae,
  EXTERNSHEET: 0x0017,
} as const;

const streamOf = (bytes: Uint8Array) => readWorkbookStream(bytes, DEFAULT_READER_LIMITS);

const recordsOf = (bytes: Uint8Array): StreamRecord[] => streamRecords(streamOf(bytes));

const ofType = (records: StreamRecord[], type: number) =>
  records.filter(entry => entry.type === type);

const cellRecord = (records: StreamRecord[], row: number, column: number) =>
  records.find(
    entry =>
      [TYPE.FORMULA, TYPE.BLANK, TYPE.NUMBER, TYPE.BOOLERR, TYPE.LABELSST, TYPE.RK].includes(
        entry.type as never
      ) &&
      readU16(entry.data, 0) === row &&
      readU16(entry.data, 2) === column
  ) as StreamRecord;

const failureOf = (run: () => unknown) => {
  try {
    run();
  } catch (error) {
    if (isExcelBridgeError(error)) return error;
    throw error;
  }
  throw new Error('expected an ExcelBridgeError');
};

const sheetjs = (bytes: Uint8Array, options: XLSX.ParsingOptions = {}) =>
  XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, ...options });

const readBack = (sheets: ExcelData[], options?: Parameters<typeof createXlsBuffer>[1]) => {
  const bytes = createXlsBuffer(sheets, options);
  return { bytes, workbook: parseXls(bytes), records: recordsOf(bytes) };
};

const valuesOf = (sheet: ParsedSheet) => sheet.data.map(row => row.map(cell => cell.value));

describe('createXlsBuffer values', () => {
  const data: CellValue[][] = [
    ['text', 'ñandú ✓ 日本', '', { text: '=not a formula' }],
    [1, -7, 0.5, 1.25, 123456.78, 2 ** 40, 0.1 + 0.2, -0, 1e-300, 536870912],
    [true, false, { error: '#N/A' }, { error: '#DIV/0!' }, { error: '#NULL!' }],
    [new Date(2024, 1, 29), new Date(2024, 2, 1, 13, 45, 30), new Date(1900, 0, 1)],
    [null, undefined, 'after gaps'],
  ];

  it('reads every value back with parseXls', () => {
    const { workbook } = readBack([{ data }]);
    const values = valuesOf(workbook.sheets[0]);
    expect(values[0]).toEqual(['text', 'ñandú ✓ 日本', '', '=not a formula']);
    expect(values[1]).toEqual([
      1,
      -7,
      0.5,
      1.25,
      123456.78,
      2 ** 40,
      0.1 + 0.2,
      0,
      1e-300,
      536870912,
    ]);
    expect(values[2]).toEqual([true, false, '#N/A', '#DIV/0!', '#NULL!']);
    expect(values[3]).toEqual([
      new Date(2024, 1, 29),
      new Date(2024, 2, 1, 13, 45, 30),
      new Date(1900, 0, 1),
    ]);
    expect(values[4]).toEqual([null, null, 'after gaps']);
    expect(workbook.sheets[0].data[3].map(cell => cell.type)).toEqual(['date', 'date', 'date']);
  });

  it('reads the same cells with SheetJS 0.20.3', () => {
    const { bytes } = readBack([{ data }]);
    const sheet = sheetjs(bytes).Sheets.Sheet1;
    expect(sheet['!ref']).toBe('A1:J5');
    expect([sheet.A1.v, sheet.B1.v, sheet.C1.v, sheet.D1.v]).toEqual(
      data[0].slice(0, 3).concat('=not a formula')
    );
    expect([sheet.A2.v, sheet.E2.v, sheet.G2.v, sheet.J2.v]).toEqual([
      1,
      123456.78,
      0.1 + 0.2,
      536870912,
    ]);
    expect([sheet.A3.t, sheet.A3.v, sheet.C3.t, sheet.C3.w]).toEqual(['b', true, 'e', '#N/A']);
    expect([sheet.A4.v, sheet.A4.z]).toEqual([dateToExcelSerial(new Date(2024, 1, 29)), 'm/d/yy']);
    expect(sheet.A5).toBeUndefined();
  });

  it('writes numbers as RK records when they fit and as NUMBER records otherwise', () => {
    const { records } = readBack([{ data }]);
    const kinds = data[1].map((_, column) => cellRecord(records, 1, column).type);
    expect(kinds).toEqual([
      TYPE.RK,
      TYPE.RK,
      TYPE.RK,
      TYPE.RK,
      TYPE.RK,
      TYPE.RK,
      TYPE.NUMBER,
      TYPE.RK,
      TYPE.NUMBER,
      TYPE.RK,
    ]);
    expect(readU32(cellRecord(records, 1, 0).data, 6)).toBe((1 << 2) | 2);
    expect(readU32(cellRecord(records, 1, 2).data, 6) & 3).toBe(3);
    expect(readU32(cellRecord(records, 1, 5).data, 6) & 3).toBe(0);
  });

  it('writes styled empty cells as BLANK records and skips unstyled ones', () => {
    const { records, workbook } = readBack([
      { data: [[null, null, undefined]], styles: { '0-1': { background: '#FFFF00' } } },
    ]);
    expect(ofType(records, TYPE.BLANK).map(entry => readU16(entry.data, 2))).toEqual([1]);
    expect(workbook.sheets[0].data).toEqual([]);
  });

  it('shares repeated strings and counts every reference', () => {
    const { records } = readBack([
      { data: [['a', 'b', 'a']] },
      { data: [['b', 'c']], options: { name: 'Two' } },
    ]);
    const [sst] = ofType(records, TYPE.SST);
    expect([readU32(sst.data, 0), readU32(sst.data, 4)]).toEqual([5, 3]);
  });

  it('writes long and many strings over CONTINUE records that both readers follow', () => {
    const long = 'z'.repeat(9000) + '日本'.repeat(3000);
    const many = Array.from({ length: 3000 }, (_, index) => `${index}: ${'ñ'.repeat(index % 40)}`);
    const wideMany = Array.from({ length: 600 }, (_, index) => `${index}✓`.repeat(index % 7));
    const rows: CellValue[][] = [
      [long],
      ...many.map(text => [text]),
      ...wideMany.map(text => [text]),
    ];
    const { bytes, records, workbook } = readBack([{ data: rows }]);
    expect(ofType(records, TYPE.CONTINUE).length).toBeGreaterThan(5);
    expect(valuesOf(workbook.sheets[0]).map(row => row[0])).toEqual(rows.map(row => row[0]));
    const sheet = sheetjs(bytes).Sheets.Sheet1;
    expect(sheet.A1.v).toBe(long);
    expect(sheet.A3001.v).toBe(many[2999]);
    expect(sheet.A3601.v).toBe(wideMany[599]);
  });

  it('points every EXTSST bucket at the start of a shared string', () => {
    const strings = Array.from({ length: 2000 }, (_, index) => `string number ${index} ✓`);
    const bytes = createXlsBuffer([{ data: strings.map(text => [text]) }]);
    const stream = streamOf(bytes);
    const records = streamRecords(stream);
    const [extsst] = ofType(records, TYPE.EXTSST);
    const bucketSize = readU16(extsst.data, 0);
    expect(bucketSize).toBe(8);
    const buckets = (extsst.data.length - 2) / 8;
    expect(buckets).toBe(strings.length / bucketSize);
    for (let bucket = 0; bucket < buckets; bucket++) {
      const position = readU32(extsst.data, 2 + bucket * 8);
      const offsetInRecord = readU16(extsst.data, 6 + bucket * 8);
      const owner = records.filter(entry => entry.offset <= position).at(-1) as StreamRecord;
      expect(position - owner.offset).toBe(offsetInRecord);
      const text = strings[bucket * bucketSize];
      expect(readU16(stream, position)).toBe(text.length);
    }
  });

  it('grows the EXTSST bucket size so the record fits', () => {
    const strings = Array.from({ length: 9000 }, (_, index) => `s${index}`);
    const records = recordsOf(createXlsBuffer([{ data: strings.map(text => [text]) }]));
    const [extsst] = ofType(records, TYPE.EXTSST);
    expect(readU16(extsst.data, 0)).toBe(9);
    expect((extsst.data.length - 2) / 8).toBe(1000);
  });

  it('writes rich text as a shared string with formatting runs', () => {
    const cell = {
      richText: [
        { text: 'Bold ', bold: true },
        { text: '' },
        { text: 'red', color: '#FF0000', fontSize: 14 },
        { text: ' plain' },
      ],
    };
    const { bytes, records, workbook } = readBack([{ data: [[cell, cell]] }]);
    expect(valuesOf(workbook.sheets[0])).toEqual([['Bold red plain', 'Bold red plain']]);
    expect(sheetjs(bytes).Sheets.Sheet1.A1.v).toBe('Bold red plain');
    const [sst] = ofType(records, TYPE.SST);
    expect(readU32(sst.data, 4)).toBe(1);
    expect(sst.data[10]).toBe(0x08);
    expect(readU16(sst.data, 11)).toBe(3);
    const fonts = ofType(records, TYPE.FONT);
    expect(fonts).toHaveLength(6);
    expect(readU16(fonts[4].data, 6)).toBe(700);
    expect(readU16(fonts[5].data, 0)).toBe(280);
  });
});

describe('createXlsBuffer formulas', () => {
  const FORMULAS = [
    'A1*2',
    '$C$5+C$5-$C5',
    '1/2^3&4<5<=6=7>=8>9<>10',
    '(-1++50%)',
    '-2^2',
    'SUM(A1:B10)',
    'ROUND(SUM($A$1:$B$10),2)',
    'IF(A1>0.5,"yes","no ""x""")',
    'IF(A1,,3)',
    'IF(A1,B1)',
    'TODAY()+PI()',
    'VLOOKUP("Apple",A2:D3,4,FALSE)',
    'INDEX(A1:C3,MATCH(5,B1:B3,0),2)',
    'SUM(INDEX(A1:C3,1,0))',
    'SUMPRODUCT((B2:B3>1)*C2:C3)',
    'SUM({1,2;3,4})',
    'AND(TRUE,FALSE,#N/A)',
    'SUM(A:B,3:5,$D:$D)',
    'SUM(A1:B2 B1:C3)',
    'SUM((A1,B2:C3))',
    'A1:INDEX(B1:B5,2)',
    "SUM('Other Sheet'!A1:A3,Second!B2)",
    "SUM('Second:Other Sheet'!A1)",
    "'O''Brien'!A1*2",
    'Second!#REF!+1',
    'CONCATENATE("a","b")&"日本"',
    'COUNTIF(A1:A9,">3")+SUMIF(A1:A9,"x",B1:B9)',
    'Rate*2',
    'SUM(Prices)',
    'LOG10(100)+ATAN2(1,1)',
    'ERROR.TYPE(#VALUE!)',
    '1E+21+0.001',
  ];
  const SHEETS: ExcelData[] = [
    { data: FORMULAS.map(formula => [{ formula, result: 1 }]), options: { name: 'Main' } },
    { data: [[1]], options: { name: 'Second' } },
    { data: [[2]], options: { name: 'Other Sheet' } },
    { data: [[3]], options: { name: "O'Brien" } },
  ];
  const names = definedNames([
    { name: 'Rate', refersTo: '0.1' },
    { name: 'Prices', refersTo: "'Other Sheet'!$A$1:$A$3" },
  ]);

  it('round trips the formula text through parseXls and SheetJS', () => {
    const { bytes, workbook } = readBack(SHEETS, { definedNames: names });
    const sheet = sheetjs(bytes).Sheets.Main;
    const sheetjsText: Record<string, string> = {
      'SUM(A:B,3:5,$D:$D)': 'SUM(A1:B65536,A3:IV5,$D1:$D65536)',
      '1E+21+0.001': '1e+21+0.001',
      'Second!#REF!+1': '#REF!+1',
    };
    FORMULAS.forEach((formula, row) => {
      expect(workbook.sheets[0].data[row][0].formula, formula).toBe(formula);
      expect(sheet[`A${row + 1}`].f, formula).toBe(sheetjsText[formula] ?? formula);
    });
  });

  it('normalises what Excel would normalise', () => {
    const { workbook } = readBack([
      {
        data: [
          [{ formula: '=sum( a1 , b2 )' }],
          [{ formula: 'B2:A1' }],
          [{ formula: 'true+false' }],
          [{ formula: "'Main'!A1" }],
          [{ formula: '{-1,+2.5,"x",TRUE,#N/A}' }],
          [{ formula: '.5+1e3' }],
          [{ formula: 'A1 + B1' }],
        ],
        options: { name: 'Main' },
      },
    ]);
    expect(workbook.sheets[0].data.map(row => row[0].formula)).toEqual([
      'SUM(A1,B2)',
      'A1:B2',
      'TRUE+FALSE',
      'Main!A1',
      '{-1,2.5,"x",TRUE,#N/A}',
      '0.5+1000',
      'A1+B1',
    ]);
  });

  it('writes each cached result type and a STRING record for text results', () => {
    const long = 'é'.repeat(9000) + '✓';
    const { bytes, records, workbook } = readBack([
      {
        data: [
          [
            { formula: '1+1', result: 2 },
            { formula: '"a"&"b"', result: 'ab' },
            { formula: '"a"&""', result: '' },
            { formula: '1>0', result: true },
            { formula: '1/0', result: { error: '#DIV/0!' } },
            { formula: 'DATE(2024,2,29)', result: new Date(2024, 1, 29) },
            { formula: 'NOW()' },
            { formula: 'REPT("é",9000)&"✓"', result: long },
          ],
        ],
      },
    ]);
    expect(workbook.sheets[0].data[0].map(cell => [cell.type, cell.value])).toEqual([
      ['number', 2],
      ['string', 'ab'],
      ['string', ''],
      ['boolean', true],
      ['error', '#DIV/0!'],
      ['date', new Date(2024, 1, 29)],
      ['string', ''],
      ['string', long],
    ]);
    expect(sheetjs(bytes).Sheets.Sheet1.H1.v).toBe(long);
    expect(ofType(records, TYPE.STRING)).toHaveLength(2);
    expect(readU16(cellRecord(records, 0, 6).data, 14)).toBe(0x0001);
    expect(readU16(cellRecord(records, 0, 0).data, 14)).toBe(0);
  });

  it('marks volatile formulas and writes IF jumps like Excel', () => {
    const { records } = readBack([
      { data: [[{ formula: 'NOW()' }, { formula: 'IF(A1,2,3)' }, { formula: 'IF(A1,22)' }]] },
    ]);
    const tokens = (column: number) => {
      const data = cellRecord(records, 0, column).data;
      return [...data.subarray(22, 22 + readU16(data, 20))];
    };
    expect(tokens(0)).toEqual([0x19, 0x01, 0, 0, 0x41, 74, 0]);
    expect(tokens(1)).toEqual([
      0x44, 0, 0, 0, 0xc0, 0x19, 0x02, 7, 0, 0x1e, 2, 0, 0x19, 0x08, 10, 0, 0x1e, 3, 0, 0x19, 0x08,
      3, 0, 0x42, 3, 1, 0,
    ]);
    expect(tokens(2)).toEqual([
      0x44, 0, 0, 0, 0xc0, 0x19, 0x02, 7, 0, 0x1e, 22, 0, 0x19, 0x08, 3, 0, 0x42, 2, 1, 0,
    ]);
  });

  it('gives each operand the class Excel expects', () => {
    const { records } = readBack(
      [
        {
          data: [
            [
              { formula: 'SUM(A1:A3)' },
              { formula: 'A1+B1:B3' },
              { formula: 'SUMPRODUCT(A1:A3*B1:B3)' },
              { formula: 'VLOOKUP(A1,B1:C3,2)' },
              { formula: 'SUM(INDEX(A1:B2,1,1))' },
              { formula: 'MMULT(A1:B2,{1;2})' },
              { formula: 'SUM(Rate)+Rate' },
            ],
          ],
        },
      ],
      { definedNames: definedNames([{ name: 'Rate', refersTo: '0.1' }]) }
    );
    const tokens = (column: number) => {
      const data = cellRecord(records, 0, column).data;
      return [...data.subarray(22, 22 + readU16(data, 20))];
    };
    expect(tokens(0)).toEqual([...ptg.area([0, 2, 0, 0]), ...ptg.funcVar(4, 1)]);
    expect(tokens(1)).toEqual([
      ...ptg.ref(0, 0, {}, CLASS.value),
      ...ptg.area([0, 2, 1, 1], {}, CLASS.value),
      ...ptg.add(),
    ]);
    expect(tokens(2)).toEqual([
      ...ptg.area([0, 2, 0, 0], {}, CLASS.array),
      ...ptg.area([0, 2, 1, 1], {}, CLASS.array),
      ...ptg.mul(),
      ...ptg.funcVar(228, 1),
    ]);
    expect(tokens(3)).toEqual([
      ...ptg.ref(0, 0, {}, CLASS.value),
      ...ptg.area([0, 2, 1, 2]),
      ...ptg.int(2),
      ...ptg.funcVar(102, 3),
    ]);
    expect(tokens(4)).toEqual([
      ...ptg.area([0, 1, 0, 1]),
      ...ptg.int(1),
      ...ptg.int(1),
      ...ptg.funcVar(29, 3, CLASS.reference),
      ...ptg.funcVar(4, 1),
    ]);
    expect(tokens(5)).toEqual([
      ...ptg.area([0, 1, 0, 1], {}, CLASS.array),
      ...ptg.array(),
      ...ptg.func(165, CLASS.array),
    ]);
    expect(tokens(6)).toEqual([
      ...ptg.name(1),
      ...ptg.funcVar(4, 1),
      ...ptg.name(1, CLASS.value),
      ...ptg.add(),
    ]);
  });

  it.each([
    ['an unknown function', 'NOSUCH(1)'],
    ['a future function', '_xlfn.XLOOKUP(1,A1:A3,B1:B3)'],
    ['an external reference', '[1]Sheet1!A1'],
    ['an unknown sheet', 'Missing!A1'],
    ['an unknown quoted sheet', "'No Sheet'!A1"],
    ['a sheet prefix without a reference', 'Main!Total'],
    ['an unknown name', 'NoSuchName+1'],
    ['a string over 255 characters', `"${'x'.repeat(256)}"`],
    ['an array string over 255 characters', `{"${'x'.repeat(256)}"}`],
    ['a row past 65,536', 'A65537'],
    ['a column past IV', 'IW1'],
    ['too few arguments', 'ROUND(1)'],
    ['too many arguments', 'ABS(1,2)'],
    ['a missing closing parenthesis', 'SUM(1'],
    ['a stray closing parenthesis', '1)'],
    ['an unterminated string', '"abc'],
    ['an unterminated quoted sheet', "'Main"],
    ['a quoted sheet without !', "'Main'A1"],
    ['an unknown error', '#OOPS!'],
    ['an empty argument list', 'SUM(,'],
    ['a bad separator', 'SUM(1;2)'],
    ['a ragged array', '{1,2;3}'],
    ['a bad array item', '{A1}'],
    ['an unclosed array', '{1,2'],
    ['an intersection with a number', 'A1 1'],
    ['a range operator with a number', 'A1:1+1'],
    ['a union of numbers', '(1,2)'],
    ['a dangling operator', '1+'],
    ['an empty formula body', ' '],
    ['a formula over 1800 bytes', Array.from({ length: 400 }, () => 'A1').join('+')],
    ['deep nesting', `${'('.repeat(20000)}1${')'.repeat(20000)}`],
    [
      'an array too wide for the record',
      `{${Array.from({ length: 300 }, () => '"abcdefghijklmnopqrstuvwxyz0123456789"').join(',')}}`,
    ],
  ])('writes only the cached value for %s', (_, formula) => {
    const { records, workbook } = readBack([
      { data: [[{ formula, result: 7 }, { formula }]], options: { name: 'Main' } },
    ]);
    expect(workbook.sheets[0].data[0]).toEqual([
      { coordinate: 'A1', rowIndex: 0, columnIndex: 0, type: 'number', value: 7 },
    ]);
    expect(ofType(records, TYPE.FORMULA)).toHaveLength(0);
  });

  it('keeps a styled cell when its formula has no result and cannot be written', () => {
    const { records } = readBack([
      { data: [[{ formula: 'NOSUCH()' }]], styles: { '0-0': { bold: true } } },
    ]);
    expect(ofType(records, TYPE.BLANK)).toHaveLength(1);
  });

  it('writes defined names with sheet scope and hidden flags, and drops names it cannot write', () => {
    const { bytes, records } = readBack(
      [
        { data: [[{ formula: 'Local*2', result: 0 }]], options: { name: 'Main' } },
        { data: [[{ formula: 'Local*2', result: 0 }]], options: { name: 'Second' } },
      ],
      {
        definedNames: definedNames([
          { name: 'Local', refersTo: 'Main!$A$1', sheet: 'Main' },
          { name: 'Local', refersTo: '=5' },
          { name: 'Secret', refersTo: 'Second!$A$1:$B$2', hidden: true },
          { name: 'Relative', refersTo: 'A1' },
          { name: 'Chain', refersTo: 'Relative*2' },
          { name: 'Lookup', refersTo: 'NOSUCH(1)' },
        ]),
      }
    );
    const workbook = sheetjs(bytes);
    expect(workbook.Workbook?.Names).toEqual([
      { Name: 'Local', Ref: 'Main!$A$1', Sheet: 0 },
      { Name: 'Local', Ref: 5 },
      { Name: 'Secret', Ref: 'Second!$A$1:$B$2' },
    ]);
    const nameRecords = ofType(records, TYPE.NAME);
    expect(nameRecords.map(entry => [readU16(entry.data, 0), readU16(entry.data, 8)])).toEqual([
      [0, 1],
      [0, 0],
      [1, 0],
    ]);
    const formulaIndex = (sheet: number) => {
      const formulas = ofType(records, TYPE.FORMULA);
      return readU16(formulas[sheet].data, 23);
    };
    expect([formulaIndex(0), formulaIndex(1)]).toEqual([1, 2]);
  });

  it('writes a self-referencing SUPBOOK and EXTERNSHEET only when 3D references are used', () => {
    const without = recordsOf(createXlsBuffer([{ data: [[{ formula: 'A2' }]] }]));
    expect(ofType(without, TYPE.SUPBOOK)).toHaveLength(0);
    const withRefs = recordsOf(
      createXlsBuffer([
        { data: [[{ formula: 'B!A1+B!A2+A!A1' }]], options: { name: 'A' } },
        { data: [], options: { name: 'B' } },
      ])
    );
    const [supbook] = ofType(withRefs, TYPE.SUPBOOK);
    expect([readU16(supbook.data, 0), readU16(supbook.data, 2)]).toEqual([2, 0x0401]);
    const [externsheet] = ofType(withRefs, TYPE.EXTERNSHEET);
    expect([...externsheet.data]).toEqual([2, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0]);
  });
});

const xfOf = (records: StreamRecord[], row: number, column: number) =>
  ofType(records, TYPE.XF)[readU16(cellRecord(records, row, column).data, 4)].data;

describe('createXlsBuffer styles', () => {
  const styled = (style: CellStyle, value: CellValue = 'x') =>
    readBack([{ data: [[value]], styles: { '0-0': style } }]);

  it('writes the 16 standard XFs and gives unstyled cells XF 15', () => {
    const { records } = readBack([{ data: [['plain']] }]);
    const xfs = ofType(records, TYPE.XF);
    expect(xfs).toHaveLength(16);
    expect(readU16(xfs[0].data, 4)).toBe(0xfff5);
    expect(readU16(xfs[15].data, 4)).toBe(0x0001);
    expect(readU16(cellRecord(records, 0, 0).data, 4)).toBe(15);
    expect(ofType(records, TYPE.FONT)).toHaveLength(4);
  });

  it('writes font attributes into a FONT record', () => {
    const { records } = styled({
      bold: true,
      italic: true,
      underline: true,
      strike: true,
      fontSize: 16,
      fontName: 'Georgia',
      color: '#FF0000',
    });
    const xf = xfOf(records, 0, 0);
    expect(readU16(xf, 0)).toBe(5);
    const font = ofType(records, TYPE.FONT)[4].data;
    expect(readU16(font, 0)).toBe(320);
    expect(readU16(font, 2)).toBe(0x0a);
    expect(readU16(font, 4)).toBe(10);
    expect(readU16(font, 6)).toBe(700);
    expect(font[10]).toBe(1);
    expect(new TextDecoder().decode(font.subarray(16))).toBe('Georgia');
  });

  it('writes fills, borders, alignment and protection into the XF record', () => {
    const { bytes, records } = styled({
      background: '#FFFF00',
      border: {
        left: 'thin',
        right: { style: 'thick', color: '#0000FF' },
        top: 'double',
        bottom: 'slantDashDot',
        diagonal: 'hair',
        diagonalUp: true,
        diagonalDown: true,
      },
      align: 'center',
      verticalAlign: 'top',
      wrapText: true,
      textRotation: -45,
      indent: 20,
      shrinkToFit: true,
      locked: false,
      hidden: true,
    });
    const xf = xfOf(records, 0, 0);
    expect(readU16(xf, 4) & 0x0003).toBe(0x0002);
    expect(xf[6]).toBe(0x02 | 0x08);
    expect(xf[7]).toBe(135);
    expect(xf[8]).toBe(15 | 0x10);
    expect(xf[9]).toBe(0x10 | 0x20 | 0x40 | 0x80);
    const borders = readU32(xf, 10);
    expect([
      borders & 0xf,
      (borders >> 4) & 0xf,
      (borders >> 8) & 0xf,
      (borders >> 12) & 0xf,
    ]).toEqual([1, 5, 6, 13]);
    expect((borders >>> 23) & 0x7f).toBe(12);
    expect(borders >>> 30).toBe(3);
    const second = readU32(xf, 14);
    expect([(second >>> 21) & 0xf, (second >>> 26) & 0x3f]).toEqual([7, 1]);
    expect(readU16(xf, 18) & 0x7f).toBe(13);
    expect(ofType(records, TYPE.PALETTE)).toHaveLength(0);
    const cell = sheetjs(bytes, { cellStyles: true }).Sheets.Sheet1.A1;
    expect(cell.s).toMatchObject({ patternType: 'solid', fgColor: { rgb: 'FFFF00' } });
  });

  it('applies a single border line to all four sides', () => {
    const { records } = styled({ border: { style: 'medium', color: '#00FF00' } });
    const borders = readU32(xfOf(records, 0, 0), 10);
    expect(borders & 0xffff).toBe(0x2222);
    expect([(borders >>> 16) & 0x7f, (borders >>> 23) & 0x7f]).toEqual([11, 11]);
    const second = readU32(xfOf(records, 0, 0), 14);
    expect([second & 0x7f, (second >>> 7) & 0x7f]).toEqual([11, 11]);
  });

  it('puts colours outside the default palette in a PALETTE record', () => {
    const { bytes, records } = styled({ background: '#1F4E78', color: '#ABCDEF' });
    const [palette] = ofType(records, TYPE.PALETTE);
    expect(readU16(palette.data, 0)).toBe(56);
    const colorAt = (index: number) =>
      [...palette.data.subarray(2 + (index - 8) * 4, 5 + (index - 8) * 4)]
        .map(byte => byte.toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase();
    const xf = xfOf(records, 0, 0);
    expect(colorAt(readU16(xf, 18) & 0x7f)).toBe('1F4E78');
    expect(colorAt(readU16(ofType(records, TYPE.FONT)[4].data, 4))).toBe('ABCDEF');
    expect(sheetjs(bytes, { cellStyles: true }).Sheets.Sheet1.A1.s).toMatchObject({
      fgColor: { rgb: '1F4E78' },
    });
  });

  it('maps colours beyond the 56 palette slots to the nearest one', () => {
    const custom = Array.from(
      { length: 56 },
      (_, index) => `#${(0x102030 + index * 0x020202).toString(16).padStart(6, '0')}`
    );
    const near = [0x010000, 0x000100, 0x000001].map(
      offset => `#${(0x102030 + 10 * 0x020202 + offset).toString(16).padStart(6, '0')}`
    );
    const colors = [...custom, ...near];
    const styles = Object.fromEntries(
      colors.map((color, index) => [`0-${index}`, { background: color }])
    );
    const { records } = readBack([{ data: [colors.map(() => 'x')], styles }]);
    const slots = colors.map((_, column) => readU16(xfOf(records, 0, column), 18) & 0x7f);
    expect(new Set(slots.slice(0, 56)).size).toBe(56);
    expect(new Set(slots.slice(56))).toEqual(new Set([slots[10]]));
    expect(slots[10]).toBe(63 - 10);
  });

  it('reuses one XF and one font for equal styles', () => {
    const style = { bold: true, background: '#C0C0C0' };
    const { records } = readBack([
      {
        data: [['a', 'b', 'c']],
        styles: { '0-0': style, '0-1': { ...style }, '0-2': { bold: true } },
      },
    ]);
    expect(ofType(records, TYPE.XF)).toHaveLength(18);
    expect(ofType(records, TYPE.FONT)).toHaveLength(5);
  });

  it('writes number formats and date formats that both readers apply', () => {
    const { bytes, workbook } = readBack([
      {
        data: [
          [1234.5, 0.25, new Date(2024, 1, 29), new Date(2024, 1, 29), 42, 3, new Date(2020, 0, 1)],
        ],
        styles: {
          '0-0': { numberFormat: '#,##0.00' },
          '0-1': { numberFormat: '0.0%' },
          '0-2': { numberFormat: 'yyyy-mm-dd' },
          '0-3': { numberFormat: '#,##0.00' },
          '0-4': { numberFormat: 'General' },
          '0-5': { numberFormat: '"€" #,##0' },
          '0-6': {},
        },
      },
    ]);
    expect(workbook.sheets[0].styles).toEqual({
      '0-0': { numberFormat: '#,##0.00' },
      '0-1': { numberFormat: '0.0%' },
      '0-2': { numberFormat: 'yyyy-mm-dd' },
      '0-5': { numberFormat: '"€" #,##0' },
    });
    expect(workbook.sheets[0].data[0].map(cell => cell.type)).toEqual([
      'number',
      'number',
      'date',
      'date',
      'number',
      'number',
      'date',
    ]);
    const sheet = sheetjs(bytes).Sheets.Sheet1;
    expect([sheet.A1.w, sheet.B1.w, sheet.C1.w, sheet.D1.z, sheet.F1.w]).toEqual([
      '1,234.50',
      '25.0%',
      '2024-02-29',
      'm/d/yy',
      '€ 3',
    ]);
  });

  it('rejects styles Excel cannot store', () => {
    expect(failureOf(() => styled({ color: 'red' })).code).toBe('INVALID_INPUT');
    expect(failureOf(() => styled({ border: 'wavy' as never })).message).toMatch(/border style/);
    expect(failureOf(() => styled({ border: { diagonal: 'thin' } })).message).toMatch(/diagonal/);
    expect(failureOf(() => styled({ textRotation: 100 })).message).toMatch(/rotation/);
    expect(failureOf(() => styled({ indent: 300 })).code).toBe('INVALID_INPUT');
  });
});

describe('createXlsBuffer layout', () => {
  it('writes merges, widths, heights, hidden rows and columns, outlines and sheet states', () => {
    const { bytes, workbook, records } = readBack([
      {
        data: [['a', 'b', 'c', 'd'], [1, 2, 3, 4], [], [5]],
        mergeCells: ['A1:B1', 'C3:D4'],
        options: {
          name: 'Layout',
          columnWidths: [20, 20, undefined as unknown as number, 12.5],
          hiddenColumns: [2],
          hiddenRows: [1],
          rowHeights: { 0: 30, 5: 18.75 },
          rowOutlineLevels: { 3: 2 },
          columnOutlineLevels: { 5: 1 },
          freezePane: { row: 1, col: 2 },
        },
      },
      { data: [['hidden']], options: { name: 'Hidden', state: 'hidden' } },
      { data: [['very']], options: { name: 'Very', state: 'veryHidden' } },
    ]);
    const [layout, hidden, very] = workbook.sheets;
    expect(layout).toMatchObject({
      name: 'Layout',
      mergeCells: ['A1:B1', 'C3:D4'],
      columnWidths: [20, 20, 2340 / 256, 12.5],
      hiddenColumns: [2],
      hiddenRows: [1],
      rowHeights: { 0: 30, 5: 18.75 },
      rowOutlineLevels: { 3: 2 },
      columnOutlineLevels: { 5: 1 },
      freezePane: { row: 1, col: 2 },
    });
    expect([hidden.state, very.state]).toEqual(['hidden', 'veryHidden']);
    const info = ofType(records, TYPE.COLINFO).map(entry => [
      readU16(entry.data, 0),
      readU16(entry.data, 2),
      readU16(entry.data, 4),
      readU16(entry.data, 8),
    ]);
    expect(info).toEqual([
      [0, 1, 5120, 2],
      [2, 2, 2340, 1],
      [3, 3, 3200, 2],
      [5, 5, 2340, 0x100],
    ]);
    const [guts] = ofType(records, TYPE.GUTS);
    expect([readU16(guts.data, 4), readU16(guts.data, 6)]).toEqual([3, 2]);
    const workbookSheets = sheetjs(bytes, { cellStyles: true });
    expect(workbookSheets.Workbook?.Sheets?.map(sheet => sheet.Hidden)).toEqual([0, 1, 2]);
    expect(workbookSheets.Sheets.Layout['!merges']).toEqual([
      { s: { r: 0, c: 0 }, e: { r: 0, c: 1 } },
      { s: { r: 2, c: 2 }, e: { r: 3, c: 3 } },
    ]);
  });

  it('writes PANE and SELECTION records for rows, columns or both', () => {
    const panes = ([{ row: 2 }, { col: 3 }, { row: 1, col: 1 }] as const).map(freezePane => {
      const records = recordsOf(createXlsBuffer([{ data: [['x']], options: { freezePane } }]));
      const [pane] = ofType(records, TYPE.PANE);
      const [selection] = ofType(records, TYPE.SELECTION);
      return [[...pane.data], selection.data[0]];
    });
    expect(panes).toEqual([
      [[0, 0, 2, 0, 2, 0, 0, 0, 2, 0], 2],
      [[3, 0, 0, 0, 0, 0, 3, 0, 1, 0], 1],
      [[1, 0, 1, 0, 1, 0, 1, 0, 0, 0], 0],
    ]);
    const plain = recordsOf(createXlsBuffer([{ data: [['x']] }]));
    expect(ofType(plain, TYPE.PANE)).toHaveLength(0);
    expect(ofType(plain, TYPE.SELECTION)[0].data[0]).toBe(3);
  });

  it('selects the first visible sheet', () => {
    const { records } = readBack([
      { data: [['a']], options: { name: 'Hidden', state: 'hidden' } },
      { data: [['b']], options: { name: 'Shown' } },
      { data: [['c']], options: { name: 'Also shown' } },
    ]);
    const windows = ofType(records, TYPE.WINDOW2).map(entry => readU16(entry.data, 0) & 0x0600);
    expect(windows).toEqual([0, 0x0600, 0]);
    expect(readU16(ofType(records, TYPE.WINDOW1)[0].data, 10)).toBe(1);
  });

  it('splits more than 1,026 merged ranges over several MERGEDCELLS records', () => {
    const mergeCells = Array.from(
      { length: 1100 },
      (_, index) => `A${index * 2 + 1}:B${index * 2 + 1}`
    );
    const { records, workbook } = readBack([{ data: [['x']], mergeCells }]);
    expect(ofType(records, TYPE.MERGEDCELLS).map(entry => readU16(entry.data, 0))).toEqual([
      1026, 74,
    ]);
    expect(workbook.sheets[0].mergeCells).toEqual(mergeCells);
  });

  it('sizes columns with autoWidth and writes ROW records in blocks of 32', () => {
    const data: CellValue[][] = Array.from({ length: 70 }, (_, index) => [`row ${index}`, index]);
    data[69] = ['a much longer text in the last row', 1];
    const { workbook, records } = readBack([{ data, options: { autoWidth: true } }]);
    expect(workbook.sheets[0].columnWidths?.[0]).toBeGreaterThan(30);
    const order = records
      .filter(entry => entry.type === TYPE.ROW || entry.type === TYPE.LABELSST)
      .map(entry => (entry.type === TYPE.ROW ? 'R' : 'C'))
      .join('');
    expect(order).toBe(
      `${'R'.repeat(32)}${'C'.repeat(32)}${'R'.repeat(32)}${'C'.repeat(32)}RRRRRRCCCCCC`
    );
  });

  it('writes an empty workbook sheet with zero dimensions', () => {
    const { workbook } = readBack([{ data: [] }, { data: [[]], options: { name: 'Two' } }]);
    expect(workbook.sheets.map(sheet => sheet.data)).toEqual([[], []]);
  });
});

describe('createXlsBuffer input checks', () => {
  const invalid: Array<[string, () => unknown, RegExp]> = [
    ['a non-array', () => createXlsBuffer({} as never), /array of sheets/],
    ['no sheets', () => createXlsBuffer([]), /at least one sheet/],
    [
      'a bad sheet name',
      () => createXlsBuffer([{ data: [], options: { name: 'a/b' } }]),
      /sheet name/,
    ],
    [
      'a duplicate sheet name',
      () =>
        createXlsBuffer([
          { data: [], options: { name: 'A' } },
          { data: [], options: { name: 'a' } },
        ]),
      /twice/,
    ],
    [
      'no visible sheet',
      () => createXlsBuffer([{ data: [], options: { state: 'hidden' } }]),
      /visible/,
    ],
    [
      'a row past the grid',
      () => createXlsBuffer([{ data: Object.assign([], { 65536: ['x'] }) }]),
      /65,536 rows/,
    ],
    [
      'a column past the grid',
      () => createXlsBuffer([{ data: [Object.assign([], { 256: 'x' })] }]),
      /256 columns/,
    ],
    [
      'a hidden row past the grid',
      () => createXlsBuffer([{ data: [], options: { hiddenRows: [70000] } }]),
      /65,536 rows/,
    ],
    [
      'a hidden column past the grid',
      () => createXlsBuffer([{ data: [], options: { hiddenColumns: [300] } }]),
      /256 columns/,
    ],
    [
      'a frozen pane past the grid',
      () => createXlsBuffer([{ data: [], options: { freezePane: { col: 300 } } }]),
      /256 columns/,
    ],
    [
      'a merge past the grid',
      () => createXlsBuffer([{ data: [], mergeCells: ['A1:IW2'] }]),
      /256 columns/,
    ],
    [
      'overlapping merges',
      () => createXlsBuffer([{ data: [], mergeCells: ['A1:B2', 'B2:C3'] }]),
      /overlap/,
    ],
    [
      'a bad column width',
      () => createXlsBuffer([{ data: [], options: { columnWidths: [300] } }]),
      /width/,
    ],
    [
      'a text column width',
      () => createXlsBuffer([{ data: [], options: { columnWidths: ['wide' as never] } }]),
      /width/,
    ],
    [
      'a bad row height',
      () => createXlsBuffer([{ data: [], options: { rowHeights: { 0: 500 } } }]),
      /height/,
    ],
    ['an empty formula', () => createXlsBuffer([{ data: [[{ formula: '' }]] }]), /needs a formula/],
    ['an invalid date', () => createXlsBuffer([{ data: [[new Date('nope')]] }]), /invalid Date/],
    ['an infinite number', () => createXlsBuffer([{ data: [[Infinity]] }]), /cannot store/],
    [
      'an unknown error',
      () => createXlsBuffer([{ data: [[{ error: '#OOPS' as never }]] }]),
      /cannot store/,
    ],
    [
      'an object value',
      () => createXlsBuffer([{ data: [[{} as never]] }]),
      /string formula or text/,
    ],
    [
      'rich text with a formula',
      () => createXlsBuffer([{ data: [[{ formula: '1', result: { richText: [] } as never }]] }]),
      /string formula or text/,
    ],
    [
      'rich text without runs',
      () => createXlsBuffer([{ data: [[{ richText: 'x' as never }]] }]),
      /richText runs/,
    ],
    [
      'a rich text run without text',
      () => createXlsBuffer([{ data: [[{ richText: [{} as never] }]] }]),
      /without text/,
    ],
    [
      'a string over 32,767 characters',
      () => createXlsBuffer([{ data: [['x'.repeat(32768)]] }]),
      /32767/,
    ],
    [
      'a bad definedNames part',
      () => createXlsBuffer([{ data: [] }], { definedNames: {} as never }),
      /definedNames/,
    ],
  ];

  it.each(invalid)('rejects %s with INVALID_INPUT', (_, run, message) => {
    const error = failureOf(run);
    expect(error.code).toBe('INVALID_INPUT');
    expect(error.message).toMatch(message);
  });

  it('rejects more than 4,050 different cell styles and 510 different fonts', () => {
    const grid = (count: number, style: (index: number) => CellStyle): ExcelData => ({
      data: Array.from({ length: Math.ceil(count / 256) }, () =>
        Array.from({ length: 256 }, () => 'x')
      ),
      styles: Object.fromEntries(
        Array.from({ length: count }, (_, index) => [
          `${Math.floor(index / 256)}-${index % 256}`,
          style(index),
        ])
      ),
    });
    expect(
      failureOf(() => createXlsBuffer([grid(4100, index => ({ numberFormat: `0"${index}"` }))]))
        .message
    ).toMatch(/4050/);
    expect(
      failureOf(() => createXlsBuffer([grid(600, index => ({ fontSize: 8 + index / 10 }))])).message
    ).toMatch(/510/);
  });
});

describe('compound file container', () => {
  it('puts a small Workbook stream in the mini stream and a large one in sectors', () => {
    const small = createXlsBuffer([{ data: [['tiny']] }]);
    const large = createXlsBuffer([
      { data: Array.from({ length: 400 }, (_, index) => [index, `${index}`]) },
    ]);
    expect(streamOf(small).length).toBeLessThan(4096);
    expect(streamOf(large).length).toBeGreaterThanOrEqual(4096);
    expect(readU32(small, 0x3c)).not.toBe(0xfffffffe);
    expect(readU32(large, 0x3c)).toBe(0xfffffffe);
    expect(sheetjs(small).Sheets.Sheet1.A1.v).toBe('tiny');
    expect(sheetjs(large).Sheets.Sheet1.B400.v).toBe('399');
  });

  it('writes DIFAT sectors when the FAT outgrows the header', () => {
    const stream = new Uint8Array(8 * 1024 * 1024);
    for (let index = 0; index < stream.length; index += 4099) stream[index] = index % 251;
    const bytes = compoundFile('Workbook', stream);
    expect(readU32(bytes, 0x48)).toBeGreaterThan(0);
    expect(readU32(bytes, 0x2c)).toBeGreaterThan(109);
    expect(streamOf(bytes)).toEqual(stream);
  });
});

describe('createXls', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  it('returns a Blob with the .xls content type', async () => {
    const blob = createXls([{ data: [['blob']] }]);
    expect(blob.type).toBe(XLS_CONTENT_TYPE);
    expect(XLS_CONTENT_TYPE).toBe('application/vnd.ms-excel');
    expect(parseXls(new Uint8Array(await blob.arrayBuffer())).sheets[0].data[0][0].value).toBe(
      'blob'
    );
  });

  it('reports a missing Blob as UNSUPPORTED', () => {
    vi.stubGlobal('Blob', undefined);
    expect(failureOf(() => createXls([{ data: [] }])).code).toBe('UNSUPPORTED');
  });
});

describe('excel-bridge/sheetjs writes .xls', () => {
  const book = () => {
    const sheet = EB.utils.aoa_to_sheet([
      ['Name', 'Qty', 'Total'],
      ['tea', 2, { t: 'n', v: 4, f: 'B2*2' }],
    ]);
    sheet.B2.z = '0.00';
    sheet['!merges'] = [EB.utils.decode_range('A3:C3')];
    const workbook = EB.utils.book_new();
    EB.utils.book_append_sheet(workbook, sheet, 'Data');
    workbook.Workbook = { ...workbook.Workbook, Names: [{ Name: 'Qty', Ref: 'Data!$B$2' }] };
    return workbook;
  };

  afterEach(() => {
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  it.each(['xls', 'biff8'] as const)(
    'writes bookType %s that SheetJS and read() understand',
    bookType => {
      const bytes = new Uint8Array(EB.write(book(), { type: 'array', bookType }));
      const theirs = sheetjs(bytes);
      expect(theirs.Sheets.Data.C2).toMatchObject({ v: 4, f: 'B2*2' });
      expect(theirs.Sheets.Data.B2.z).toBe('0.00');
      expect(theirs.Sheets.Data['!merges']).toEqual([{ s: { r: 2, c: 0 }, e: { r: 2, c: 2 } }]);
      expect(theirs.Workbook?.Names).toEqual([{ Name: 'Qty', Ref: 'Data!$B$2' }]);
      const ours = EB.read(bytes, { type: 'array' });
      expect(ours.Sheets.Data.C2).toMatchObject({ t: 'n', v: 4, f: 'B2*2' });
      expect(EB.write(book(), { type: 'base64', bookType })).toMatch(/^0M8R4KGx/);
    }
  );

  it('refuses the string output type for .xls', () => {
    expect(failureOf(() => EB.write(book(), { type: 'string', bookType: 'xls' })).message).toMatch(
      /'string' output type invalid for 'xls' files/
    );
  });

  it('writes a .xls file by its extension in Node.js', () => {
    const directory = mkdtempSync(join(tmpdir(), 'excel-bridge-xls-'));
    try {
      const path = join(directory, 'out.xls');
      EB.writeFile(book(), path);
      const bytes = new Uint8Array(readFileSync(path));
      expect(parseXls(bytes).sheets[0].data[1][2].formula).toBe('B2*2');
      expect(EB.readFile(path).Sheets.Data.C2.f).toBe('B2*2');
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  });

  it('downloads a .xls file in a browser with the .xls content type', () => {
    vi.spyOn(process, 'getBuiltinModule').mockReturnValue(undefined as never);
    const link = {
      href: '',
      download: '',
      style: { display: '' },
      click: vi.fn(),
      remove: vi.fn(),
    };
    vi.stubGlobal('document', { createElement: vi.fn(() => link), body: { appendChild: vi.fn() } });
    const createObjectURL = vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:fake');
    vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => undefined);
    vi.useFakeTimers();
    try {
      EB.writeFile(book(), 'report.xls');
      expect(link.download).toBe('report.xls');
      expect((createObjectURL.mock.calls[0][0] as Blob).type).toBe(XLS_CONTENT_TYPE);
    } finally {
      vi.useRealTimers();
    }
  });
});
