import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import * as fs from 'node:fs';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import * as XLSX from '@e965/xlsx';
import * as EB from '../src/sheetjs';
import { ExcelReader } from '../src';
import type { FileSystemLike, WorkBook, WorkSheet } from '../src/sheetjs';
import { canonical, withTimeZone } from './helpers/sheetjs';

const zone = withTimeZone('Europe/Madrid');
beforeAll(zone.set);
afterAll(zone.restore);

type Utils = typeof EB.utils;

const model = (utils: Utils): WorkBook => {
  const sheet = utils.aoa_to_sheet([
    ['Item', 'Price', 'When', 'Ok', 'Error', 'Total'],
    [
      'tea',
      2.5,
      new Date(2024, 0, 15, 9, 30),
      true,
      { t: 'e', v: 42 },
      { t: 'n', v: 5, f: 'B2*2' },
    ],
    ['cake', -1234.5, new Date(2023, 11, 31), false, null, { t: 'n', f: 'SUM(B2:B3)' }],
    [
      null,
      { t: 'n', v: 0.25, z: '0.00%' },
      { t: 'd', v: new Date(Date.UTC(2024, 1, 29, 18)) },
      'x',
      { t: 's', v: '=text' },
    ],
  ]);
  sheet.B2.z = '#,##0.00';
  sheet.C3.z = 'yyyy-mm-dd';
  sheet.A2.l = { Target: 'https://example.com/tea', Tooltip: 'Tea' };
  sheet.A3.l = { Target: '#Notes!A1' };
  sheet.D4.l = { Target: 'ftp://not-allowed.example' };
  sheet['!merges'] = [utils.decode_range('A6:C7'), utils.decode_range('D9:D9')];
  sheet['!cols'] = [
    { wch: 20 },
    { wpx: 100 },
    { width: 15 },
    { hidden: true },
    { wch: 400 },
    { level: 2 },
  ];
  sheet['!rows'] = [{ hpt: 30 }, { hpx: 20 }, { hidden: true }, { hpt: 600, level: 1 }];
  sheet['!autofilter'] = { ref: 'A1:F4' };
  sheet['!margins'] = { left: 0.5, right: 0.5, top: 1, bottom: 1, header: 0.3, footer: 0.3 };
  sheet['!ref'] = 'A1:F9';
  const notes = utils.json_to_sheet([
    { note: 'first', when: new Date(2024, 5, 1) },
    { note: 'second' },
  ]);
  const hidden = utils.aoa_to_sheet([['secret']]);
  const workbook = utils.book_new(sheet, 'Data');
  utils.book_append_sheet(workbook, notes, 'Notes');
  utils.book_append_sheet(workbook, hidden, 'Hidden');
  utils.book_set_sheet_visibility(workbook, 'Hidden', 1);
  workbook.Props = { Title: 'Report', Author: 'Ada', Subject: 'Q1' };
  workbook.Workbook = {
    ...workbook.Workbook,
    Names: [
      { Name: 'Prices', Ref: 'Data!$B$2:$B$3' },
      { Name: 'LocalName', Ref: 'Notes!$A$1', Sheet: 1 },
      { Name: '_xlnm.Print_Area', Ref: 'Data!$A$1:$B$2', Sheet: 0 },
    ],
  };
  return workbook;
};

const xlsxBytes = (output: unknown): Uint8Array => new Uint8Array(output as ArrayBuffer);

describe('write xlsx and read it back with SheetJS 0.20.3', () => {
  const ours = () => xlsxBytes(EB.write(model(EB.utils), { type: 'array', bookType: 'xlsx' }));
  const theirs = () =>
    xlsxBytes(
      XLSX.write(model(XLSX.utils as unknown as Utils), { type: 'array', bookType: 'xlsx' })
    );

  it('builds the same model with both libraries', () => {
    expect(canonical(model(EB.utils))).toEqual(canonical(model(XLSX.utils as unknown as Utils)));
  });

  it.each([{}, { cellDates: true }, { cellNF: true }])(
    'reads the same values, formats and formulas with %j',
    options => {
      const fromOurs = XLSX.read(ours(), { ...options });
      const fromTheirs = XLSX.read(theirs(), { ...options });
      expect(fromOurs.SheetNames).toEqual(fromTheirs.SheetNames);
      for (const name of fromTheirs.SheetNames) {
        const got = { ...fromOurs.Sheets[name] };
        const want = { ...fromTheirs.Sheets[name], '!ref': got['!ref'] };
        delete want.F3;
        for (const jsonOptions of [{}, { header: 1 as const }, { raw: false }, { defval: null }]) {
          expect(canonical(XLSX.utils.sheet_to_json(got, jsonOptions))).toEqual(
            canonical(XLSX.utils.sheet_to_json(want, jsonOptions))
          );
        }
        expect(XLSX.utils.sheet_to_csv(got)).toBe(XLSX.utils.sheet_to_csv(want));
        expect(XLSX.utils.sheet_to_formulae(got)).toEqual(XLSX.utils.sheet_to_formulae(want));
        expect(got['!merges']).toEqual(
          want['!merges']?.filter(merge => merge.s.r !== merge.e.r || merge.s.c !== merge.e.c)
        );
        expect(got['!autofilter']).toEqual(want['!autofilter']);
      }
    }
  );

  it('writes the same column widths, row heights and visibility', () => {
    const fromOurs = XLSX.read(ours(), { cellStyles: true });
    const fromTheirs = XLSX.read(theirs(), { cellStyles: true });
    const columns = (sheet: WorkSheet) =>
      (sheet['!cols'] ?? []).map(column =>
        column ? { width: column.width, hidden: column.hidden } : column
      );
    const ourColumns = columns(fromOurs.Sheets.Data);
    const theirColumns = columns(fromTheirs.Sheets.Data);
    expect(ourColumns.slice(0, 3)).toEqual(theirColumns.slice(0, 3));
    expect(ourColumns[3]?.hidden).toBe(true);
    expect(ourColumns[4]?.width).toBe(255);
    expect(fromOurs.Sheets.Data['!cols']?.[5]?.level).toBe(2);
    expect(fromOurs.Sheets.Data['!rows']?.slice(0, 3)).toEqual(
      fromTheirs.Sheets.Data['!rows']?.slice(0, 3)
    );
    expect(fromOurs.Sheets.Data['!rows']?.[3]).toMatchObject({ hpt: 409.5, level: 1 });
    expect(fromOurs.Workbook?.Sheets?.map(sheet => sheet.Hidden)).toEqual([0, 0, 1]);
    expect(fromOurs.Props).toMatchObject({ Title: 'Report', Author: 'Ada', Subject: 'Q1' });
    expect(fromOurs.Workbook?.Names?.map(name => [name.Name, name.Ref, name.Sheet])).toEqual(
      expect.arrayContaining([
        ['Prices', 'Data!$B$2:$B$3', undefined],
        ['LocalName', 'Notes!$A$1', 1],
      ])
    );
  });

  it('writes a formula without a cached value for Excel to calculate', () => {
    expect(EB.read(ours(), { sheetStubs: true }).Sheets.Data.F3).toEqual({
      t: 'z',
      f: 'SUM(B2:B3)',
      v: 0,
    });
  });

  it('writes the links it can and skips the ones the writer rejects', () => {
    const sheet = XLSX.read(ours()).Sheets.Data;
    expect(sheet.A2.l).toMatchObject({ Target: 'https://example.com/tea', Tooltip: 'Tea' });
    expect(sheet.A3.l).toMatchObject({ Target: '#Notes!A1' });
    expect(sheet.D4.l).toBeUndefined();
  });

  it('reads its own output back the same way SheetJS reads its own', () => {
    const fromOurs = EB.read(ours(), { cellDates: true });
    const fromTheirs = XLSX.read(theirs(), { cellDates: true });
    for (const name of fromTheirs.SheetNames) {
      const options = { header: 1 as const, blankrows: false };
      expect(canonical(EB.utils.sheet_to_json(fromOurs.Sheets[name], options))).toEqual(
        canonical(XLSX.utils.sheet_to_json(fromTheirs.Sheets[name], options))
      );
    }
  });

  it('writes the page margins through pageSetup', () => {
    const parsed = new ExcelReader().parseFromBuffer(ours());
    expect(parsed.sheets[0].pageSetup?.margins).toEqual({
      left: 0.5,
      right: 0.5,
      top: 1,
      bottom: 1,
      header: 0.3,
      footer: 0.3,
    });
  });

  it('writes shared strings with bookSST', () => {
    const bytes = xlsxBytes(EB.write(model(EB.utils), { type: 'array', bookSST: true }));
    expect(Object.keys(unzipSync(bytes))).toContain('xl/sharedStrings.xml');
  });

  it('takes Props from the write options', () => {
    const bytes = xlsxBytes(
      EB.write(model(EB.utils), { type: 'array', Props: { Author: 'Grace' } })
    );
    expect(XLSX.read(bytes).Props?.Author).toBe('Grace');
  });
});

describe('write output types', () => {
  const workbook = () =>
    EB.utils.book_new(
      EB.utils.aoa_to_sheet([
        ['a', 1],
        ['b,c', 'd"e'],
      ]),
      'S'
    );

  it('returns an ArrayBuffer, a Buffer, base64 and a binary string for xlsx', () => {
    const array = EB.write(workbook(), { type: 'array', bookType: 'xlsx' });
    expect(array).toBeInstanceOf(ArrayBuffer);
    const buffer = EB.write(workbook(), { type: 'buffer' });
    expect(Buffer.isBuffer(buffer)).toBe(true);
    const base64 = EB.write(workbook(), { type: 'base64' });
    const binary = EB.write(workbook(), { type: 'binary' });
    for (const bytes of [
      new Uint8Array(array),
      buffer,
      Uint8Array.from(atob(base64), character => character.charCodeAt(0)),
      Uint8Array.from(binary, character => character.charCodeAt(0)),
    ]) {
      expect(XLSX.utils.sheet_to_csv(XLSX.read(bytes).Sheets.S)).toBe('a,1\n"b,c","d""e"');
    }
    expect(EB.writeXLSX(workbook(), { type: 'array' })).toBeInstanceOf(ArrayBuffer);
  });

  it('returns a Uint8Array when Buffer is missing', () => {
    vi.stubGlobal('Buffer', undefined);
    try {
      const bytes = EB.write(workbook(), { type: 'buffer' });
      expect(bytes).toBeInstanceOf(Uint8Array);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it.each(['string', 'base64', 'binary', 'buffer', 'array'] as const)(
    'writes CSV as %s like SheetJS',
    type => {
      const actual = EB.write(workbook(), { type, bookType: 'csv', FS: ';' });
      const expected = XLSX.write(
        XLSX.utils.book_new(
          XLSX.utils.aoa_to_sheet([
            ['a', 1],
            ['b,c', 'd"e'],
          ]),
          'S'
        ),
        {
          type,
          bookType: 'csv',
          FS: ';',
        }
      );
      expect(canonical(type === 'array' ? new Uint8Array(actual) : actual)).toEqual(
        canonical(type === 'array' ? new Uint8Array(expected) : expected)
      );
    }
  );

  it('picks the CSV sheet by name or index', () => {
    const book = workbook();
    EB.utils.book_append_sheet(book, EB.utils.aoa_to_sheet([['second']]), 'T');
    expect(EB.write(book, { type: 'string', bookType: 'csv', sheet: 'T' })).toBe('second');
    expect(EB.write(book, { type: 'string', bookType: 'csv', sheet: 1 })).toBe('second');
    expect(() => EB.write(book, { type: 'string', bookType: 'csv', sheet: 'Nope' })).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
  });

  it('rejects the outputs and formats it does not support', () => {
    expect(() => EB.write(workbook(), { type: 'string', bookType: 'xlsx' })).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
    expect(() => EB.write(workbook(), { bookType: 'xlsx' })).toThrow(/Unrecognized type/);
    expect(() => EB.write(workbook(), undefined as unknown as { type: 'array' })).toThrow(
      /Unrecognized type/
    );
    expect(() =>
      EB.write(workbook(), { type: 'array', bookType: 'ods' as unknown as 'xlsx' })
    ).toThrow(expect.objectContaining({ code: 'UNSUPPORTED' }));
    expect(() => EB.write(workbook(), { type: 'string', bookType: 'xls' })).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
    expect(() => EB.write({ SheetNames: [], Sheets: {} }, { type: 'array' })).toThrow(
      /Workbook is empty/
    );
    expect(() => EB.write({ SheetNames: ['Gone'], Sheets: {} }, { type: 'array' })).toThrow(
      /Cannot find sheet "Gone"/
    );
  });

  it('writes a sheet without a range as an empty sheet', () => {
    const bytes = xlsxBytes(
      EB.write(
        { SheetNames: ['Empty'], Sheets: { Empty: { A1: { t: 's', v: 'outside' } } } },
        { type: 'array' }
      )
    );
    expect(XLSX.read(bytes).Sheets.Empty.A1).toBeUndefined();
  });

  it('converts odd cells the way SheetJS writes them', () => {
    const sheet: WorkSheet = {
      A1: { t: 'n', v: NaN },
      B1: { t: 'n', v: Infinity },
      C1: { t: 'n', v: '12' },
      D1: { t: 'e', w: '#REF!' },
      E1: { t: 'e', v: 0x2b },
      F1: { t: 'd', v: '2024-01-15T00:00:00.000Z' },
      G1: { t: 'd', v: 'not a date' },
      H1: { t: 'd', v: true },
      I1: { t: 'b', v: 1 },
      J1: { t: 's', v: 12 },
      K1: { t: 's' },
      L1: { t: 'b' },
      M1: { t: 'z', z: '0.00' },
      N1: { v: 7 } as unknown as WorkSheet[string],
      O1: { t: 'n', z: 4, v: 1234.5 },
      P1: { t: 'n', z: 'General', v: 1 },
      Q1: 'not a cell',
      R1: { t: 'n' },
      '!ref': 'A1:R1',
    };
    const parsed = new ExcelReader().parseFromBuffer(
      xlsxBytes(EB.write({ SheetNames: ['S'], Sheets: { S: sheet } }, { type: 'array' }))
    );
    const cells = parsed.sheets[0].data[0].map(cell => [cell.type, cell.value]);
    expect(cells).toEqual([
      ['error', '#VALUE!'],
      ['error', '#DIV/0!'],
      ['number', 12],
      ['error', '#REF!'],
      ['empty', null],
      ['date', new Date(2024, 0, 15)],
      ['empty', null],
      ['empty', null],
      ['boolean', true],
      ['string', '12'],
      ['empty', null],
      ['empty', null],
      ['empty', null],
      ['number', 7],
      ['number', 1234.5],
      ['number', 1],
    ]);
    expect(parsed.sheets[0].styles?.['0-12']?.numberFormat).toBe('0.00');
    expect(parsed.sheets[0].styles?.['0-14']?.numberFormat).toBe('#,##0.00');
    expect(parsed.sheets[0].styles?.['0-15']).toBeUndefined();
  });
});

describe('read input types', () => {
  const bytes = () =>
    xlsxBytes(
      EB.write(EB.utils.book_new(EB.utils.aoa_to_sheet([['x', 1]]), 'S'), { type: 'array' })
    );
  const csv = (workbook: WorkBook) =>
    EB.utils.sheet_to_csv(workbook.Sheets[workbook.SheetNames[0]]);

  it('reads every input type SheetJS accepts', () => {
    const data = bytes();
    const base64 = btoa(String.fromCharCode(...data));
    const binary = String.fromCharCode(...data);
    for (const workbook of [
      EB.read(data),
      EB.read(data.buffer.slice(0)),
      EB.read(Buffer.from(data), { type: 'buffer' }),
      EB.read(Array.from(data), { type: 'array' }),
      EB.read(new DataView(data.buffer)),
      EB.read(base64),
      EB.read(`data:application/octet-stream;base64,${base64}`, { type: 'base64' }),
      EB.read(binary, { type: 'binary' }),
    ]) {
      expect(csv(workbook)).toBe('x,1');
    }
  });

  it('rejects inputs it cannot read', () => {
    expect(() => EB.read(42 as unknown as string)).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
    expect(() => EB.read('a,b\n1,2')).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT', message: expect.stringContaining('base64') })
    );
    const legacy = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
    expect(() => EB.read(legacy)).toThrow(expect.objectContaining({ code: 'INVALID_FILE' }));
    expect(() => EB.read('<table><tr><td>1</td></tr></table>', { type: 'string' })).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED' })
    );
    expect(() => EB.read(new TextEncoder().encode('  <?xml version="1.0"?><Workbook/>'))).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED' })
    );
    expect(() => EB.read(new Uint8Array([0x50, 0x4b, 3, 4, 0, 0]))).toThrow(
      expect.objectContaining({ code: 'INVALID_FILE' })
    );
  });

  it('decodes CSV bytes as UTF-8, UTF-16 and with a byte order mark', () => {
    const text = 'name,city\nAda,Zürich';
    const utf16le = new Uint8Array([
      0xff,
      0xfe,
      ...new Uint8Array(new Uint16Array(Array.from(text, c => c.charCodeAt(0))).buffer),
    ]);
    const utf16be = new Uint8Array([
      0xfe,
      0xff,
      ...Array.from(text).flatMap(c => [0, c.charCodeAt(0)]),
    ]);
    for (const input of [
      new TextEncoder().encode(text),
      new TextEncoder().encode(`\ufeff${text}`),
      utf16le,
      utf16be,
    ]) {
      expect(EB.read(input).Sheets.Sheet1.A2.v).toBe('Ada');
      expect(EB.read(input).Sheets.Sheet1.B2.v).toBe('Zürich');
    }
    expect(EB.read(new TextEncoder().encode('PKey,value\n1,2')).Sheets.Sheet1.A1.v).toBe('PKey');
    expect(EB.read('a,b', { type: 'string', bookSheets: true })).toEqual({
      SheetNames: ['Sheet1'],
    });
  });
});

describe('read CSV like SheetJS 0.20.3', () => {
  const SAMPLES = [
    'Name,Qty,When,Flag\n"a ""q""",1,2024-01-15,TRUE\nb,"1,234",1/15/2024,false\n\n,,,\n c ,(5),13:45,#N/A',
    'sep=;\r\nName;Qty;F\r\nx;$5;=SUM(A1)\r\ny;50%;="lit"\r\nz;-;=',
    'one\ttwo\tthree\n1\t2\t3\n"tab\tin";"semi;colon";x',
    'a|b|c\n1|2|3',
    'only one field',
    'trailing,comma,\nnext,row,\r\n"multi\nline",x,"unterminated',
    'dates\n2024-01-15 10:30\n2024-01-15T10:30:45\n2024-01-15T10:30:45.5Z\n3:30 PM\n12:15:30.25\n7 pm\n7:05:10 am\n2:3.5\n1:2.5:3\nJan 15 2024\nJanuary 15, 2024\nFebruar 3 2024\n31/12/2024\n2024/12/31\n15-jan\n12 abc\n5:61\n99999-1-1',
    'x\n\n\n"',
  ];

  it.each([
    {},
    { cellDates: true },
    { raw: true },
    { cellText: false },
    { cellNF: true },
    { FS: '|' },
    { sheetRows: 2 },
    { UTC: false },
    { cellDates: true, UTC: false },
  ])('parses the samples the same way with %j', options => {
    for (const sample of SAMPLES) {
      const expected = XLSX.read(sample, { type: 'string', ...options });
      const actual = EB.read(sample, { type: 'string', ...options });
      expect(canonical(actual.Sheets.Sheet1)).toEqual(canonical(expected.Sheets.Sheet1));
    }
  });

  it('formats recognised dates with dateNF the same way', () => {
    for (const sample of SAMPLES.map(text => text.replace('\n99999-1-1', ''))) {
      const options = { type: 'string' as const, dateNF: 'yyyy-mm-dd' };
      expect(canonical(EB.read(sample, options).Sheets.Sheet1)).toEqual(
        canonical(XLSX.read(sample, options).Sheets.Sheet1)
      );
    }
  });
});

describe('readFile and writeFile', () => {
  let directory = '';
  beforeAll(() => {
    directory = mkdtempSync(join(tmpdir(), 'excel-bridge-sheetjs-'));
    XLSX.set_fs(fs);
  });
  afterAll(() => rmSync(directory, { recursive: true, force: true }));
  afterEach(() => {
    EB.set_fs(undefined as unknown as FileSystemLike);
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
  });

  const workbook = () =>
    EB.utils.book_new(
      EB.utils.aoa_to_sheet([
        ['Name', 'Qty'],
        ['tea', 2],
      ]),
      'Data'
    );

  it('writes and reads .xlsx and .csv files in Node.js', () => {
    const xlsxPath = join(directory, 'out.xlsx');
    const csvPath = join(directory, 'out.csv');
    const plainPath = join(directory, 'noextension');
    EB.writeFile(workbook(), xlsxPath);
    EB.writeFile(workbook(), csvPath);
    EB.writeFile(workbook(), plainPath);
    EB.writeFileXLSX(workbook(), join(directory, 'forced.csv'));

    expect(XLSX.utils.sheet_to_csv(XLSX.readFile(xlsxPath).Sheets.Data)).toBe('Name,Qty\ntea,2');
    expect(readFileSync(csvPath, 'utf8')).toBe('\ufeffName,Qty\ntea,2');
    expect(EB.utils.sheet_to_json(EB.readFile(xlsxPath).Sheets.Data)).toEqual([
      { Name: 'tea', Qty: 2 },
    ]);
    expect(EB.utils.sheet_to_json(EB.readFile(csvPath).Sheets.Sheet1)).toEqual([
      { Name: 'tea', Qty: 2 },
    ]);
    expect(EB.read(plainPath, { type: 'file' }).SheetNames).toEqual(['Data']);
    expect(EB.readFile(join(directory, 'forced.csv')).SheetNames).toEqual(['Data']);
  });

  it('refuses file types it cannot write', () => {
    expect(() => EB.writeFile(workbook(), join(directory, 'out.ods'))).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED' })
    );
    expect(() =>
      EB.writeFile(workbook(), join(directory, 'out.ods'), { bookType: 'csv' })
    ).not.toThrow();
  });

  it('uses the file system given to set_fs', () => {
    const files = new Map<string, Uint8Array | string>();
    const memory: FileSystemLike = {
      readFileSync: path => files.get(path) as Uint8Array,
      writeFileSync: (path, data) => void files.set(path, data),
    };
    EB.set_fs(memory);
    EB.set_cptable({});
    EB.writeFile(workbook(), 'memory.xlsx');
    expect(files.get('memory.xlsx')).toBeInstanceOf(Uint8Array);
    expect(EB.readFile('memory.xlsx').SheetNames).toEqual(['Data']);
  });

  it('downloads in a browser and refuses readFile there', () => {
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
      EB.writeFile(workbook(), 'report.xlsx');
      expect(link.download).toBe('report.xlsx');
      EB.writeFile(workbook(), 'report.csv');
      expect(link.download).toBe('report.csv');
      expect((createObjectURL.mock.calls[1][0] as Blob).type).toBe('text/csv;charset=utf-8');
      expect(() => EB.readFile('report.xlsx')).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED' })
      );
      expect(() => EB.read('report.xlsx', { type: 'file' })).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED' })
      );
    } finally {
      vi.useRealTimers();
    }
  });

  it('reads files written by SheetJS from disk', () => {
    const path = join(directory, 'sheetjs.xlsx');
    writeFileSync(
      path,
      XLSX.write(XLSX.utils.book_new(XLSX.utils.aoa_to_sheet([[1, 'two']]), 'S'), {
        type: 'buffer',
        bookType: 'xlsx',
      })
    );
    expect(EB.utils.sheet_to_csv(EB.readFile(path).Sheets.S)).toBe('1,two');
    expect(typeof fs.readFileSync).toBe('function');
  });

  it('shows the strings of the generated workbook in its shared strings part', () => {
    const files = unzipSync(xlsxBytes(EB.write(workbook(), { type: 'array', bookSST: true })));
    expect(strFromU8(files['xl/sharedStrings.xml'])).toContain('tea');
  });
});

describe('legacy .xls input', () => {
  const sheetsOf = (workbook: WorkBook) =>
    workbook.SheetNames.map(name => ({
      name,
      rows: XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, raw: false }),
    }));

  it.each(['sheetjs-values.xls', 'sheetjs-1904.xls'])(
    'reads %s with parseXls and gives the rows SheetJS gives',
    fixture => {
      const bytes = readFileSync(join(__dirname, 'fixtures', fixture));
      const ours = EB.read(bytes);
      const theirs = XLSX.read(bytes);
      expect(ours.SheetNames).toEqual(theirs.SheetNames);
      expect(
        ours.SheetNames.map(name => EB.utils.sheet_to_json(ours.Sheets[name], { header: 1 }))
      ).toEqual(
        theirs.SheetNames.map(name => XLSX.utils.sheet_to_json(theirs.Sheets[name], { header: 1 }))
      );
      expect(sheetsOf(ours).length).toBe(theirs.SheetNames.length);
    }
  );
});
