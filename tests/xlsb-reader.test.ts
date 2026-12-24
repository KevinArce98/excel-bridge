import { describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import {
  ExcelBridgeError,
  createExcelFileBuffer,
  createXlsbBuffer,
  detectSpreadsheetFormat,
  isExcelBridgeError,
  parseXlsb,
  parseXlsbFromFile,
} from '../src';
import type { ParsedSheet } from '../src';
import { fixture } from './helpers/read';
import { concat, f64, u16, u32 } from './helpers/xls';
import {
  BRT,
  brt,
  buildXlsb,
  cell,
  numberCell,
  relationshipsXml,
  richString,
  rk,
  rowHeader,
  sheetBin,
  shortCell,
  sstBin,
  stringCell,
  stylesBin,
  wide,
  workbookBin,
} from './helpers/xlsb';

const DATE_XF = 1;
const CUSTOM_DATE_XF = 2;
const CUSTOM_NUMBER_XF = 3;
const TEXT_XF = 4;

const formatStyles = () =>
  stylesBin(
    [
      [164, 'dd/mm/yyyy hh:mm'],
      [165, '0.000 "kg"'],
    ],
    [0, 14, 164, 165, 49]
  );

const readSheet = (records: Uint8Array[], spec: Parameters<typeof buildXlsb>[0] = {}) =>
  parseXlsb(buildXlsb({ sheetParts: [sheetBin(records)], ...spec })).sheets[0];

const valuesOf = (sheet: ParsedSheet) => sheet.data.map(row => row.map(cell => cell.value));

const failureOf = (run: () => unknown): ExcelBridgeError => {
  try {
    run();
  } catch (error) {
    if (isExcelBridgeError(error)) return error;
    throw error;
  }
  throw new Error('expected an ExcelBridgeError');
};

describe('parseXlsb cell values', () => {
  it('reads every kind of cell record', () => {
    const sheet = readSheet(
      [
        rowHeader(0),
        brt(BRT.CELL_RK, cell(0), rk(42)),
        brt(BRT.CELL_RK, cell(1), u32((((1234 << 2) | 3) >>> 0) >>> 0)),
        numberCell(2, 1.5),
        brt(BRT.CELL_BOOL, cell(3), [1]),
        brt(BRT.CELL_BOOL, cell(4), [0]),
        brt(BRT.CELL_ERROR, cell(5), [0x07]),
        stringCell(6, 'inline'),
        rowHeader(1),
        brt(BRT.FORMULA_STRING, cell(0), wide('cached'), u16(0), u32(0), u32(0)),
        brt(BRT.FORMULA_NUMBER, cell(1), f64(-3.25), u16(0), u32(0), u32(0)),
        brt(BRT.FORMULA_BOOL, cell(2), [1], u16(0), u32(0), u32(0)),
        brt(BRT.FORMULA_ERROR, cell(3), [0x2a], u16(0), u32(0), u32(0)),
        brt(BRT.CELL_RICH_STRING, cell(4), richString('rich', { runs: [[0, 1]] })),
        brt(BRT.CELL_BLANK, cell(5)),
        brt(BRT.CELL_ERROR, cell(6), [0x99]),
      ],
      { styles: formatStyles() }
    );

    expect(valuesOf(sheet)).toEqual([
      [42, 12.34, 1.5, true, false, '#DIV/0!', 'inline'],
      ['cached', -3.25, true, '#N/A', 'rich', null, '#N/A'],
    ]);
    expect(sheet.data[1][0]).toEqual({
      coordinate: 'A2',
      rowIndex: 1,
      columnIndex: 0,
      type: 'string',
      value: 'cached',
    });
    expect(sheet.data[1][5].type).toBe('empty');
  });

  it('reads RK numbers in all four encodings', () => {
    const float = (value: number) => {
      const view = new DataView(new ArrayBuffer(8));
      view.setFloat64(0, value, true);
      return view.getUint32(4, true);
    };
    const sheet = readSheet([
      rowHeader(0),
      brt(BRT.CELL_RK, cell(0), rk(-5)),
      brt(BRT.CELL_RK, cell(1), u32((((-250 << 2) | 3) >>> 0) >>> 0)),
      brt(BRT.CELL_RK, cell(2), u32(float(2.5))),
      brt(BRT.CELL_RK, cell(3), u32((float(1.5) | 1) >>> 0)),
    ]);
    expect(valuesOf(sheet)).toEqual([[-5, -2.5, 2.5, 0.015]]);
  });

  it('reads short cells that follow the previous column', () => {
    const sheet = readSheet(
      [
        rowHeader(0),
        brt(BRT.SHORT_BLANK, shortCell()),
        brt(BRT.SHORT_RK, shortCell(), rk(7)),
        brt(BRT.SHORT_ERROR, shortCell(), [0x24]),
        brt(BRT.SHORT_BOOL, shortCell(), [1]),
        brt(BRT.SHORT_REAL, shortCell(), f64(0.5)),
        brt(BRT.SHORT_STRING, shortCell(), wide('s')),
        brt(BRT.SHORT_SHARED_STRING, shortCell(), u32(1)),
        brt(BRT.SHORT_RICH_STRING, shortCell(), richString('r')),
        rowHeader(2),
        brt(BRT.CELL_RK, cell(3), rk(1)),
        brt(BRT.SHORT_RK, shortCell(), rk(2)),
      ],
      { strings: sstBin([richString('zero'), richString('one')]) }
    );
    expect(valuesOf(sheet)).toEqual([
      [null, 7, '#NUM!', true, 0.5, 's', 'one', 'r'],
      undefined,
      [null, null, null, 1, 2],
    ]);
  });

  it('reads shared strings, keeping only the text of rich and phonetic items', () => {
    const sheet = readSheet(
      [
        rowHeader(0),
        brt(BRT.CELL_SHARED_STRING, cell(0), u32(0)),
        brt(BRT.CELL_SHARED_STRING, cell(1), u32(1)),
        brt(BRT.CELL_SHARED_STRING, cell(2), u32(2)),
        brt(BRT.CELL_SHARED_STRING, cell(3), u32(3)),
        brt(BRT.CELL_SHARED_STRING, cell(4), u32(99)),
      ],
      {
        strings: sstBin([
          richString('plain'),
          richString('bold part', {
            runs: [
              [0, 1],
              [4, 0],
            ],
          }),
          richString('日本語', { phonetic: true }),
          richString(''),
        ]),
      }
    );
    expect(valuesOf(sheet)).toEqual([['plain', 'bold part', '日本語', '', '']]);
  });

  it('turns infinite and NaN numbers into #NUM!', () => {
    const sheet = readSheet([rowHeader(0), numberCell(0, Infinity), numberCell(1, NaN)]);
    expect(valuesOf(sheet)).toEqual([['#NUM!', '#NUM!']]);
  });

  it('ignores cells outside the sheet data and unknown records', () => {
    const sheet = parseXlsb(
      buildXlsb({
        sheetParts: [
          concat([
            brt(BRT.BEGIN_SHEET),
            numberCell(0, 99),
            brt(BRT.BEGIN_SHEET_DATA),
            rowHeader(0),
            brt(0x1234, [1, 2, 3]),
            numberCell(0, 1),
            brt(BRT.END_SHEET_DATA),
            rowHeader(5),
            brt(BRT.END_SHEET),
          ]),
        ],
      })
    ).sheets[0];
    expect(valuesOf(sheet)).toEqual([[1]]);
  });
});

describe('parseXlsb dates and number formats', () => {
  const dateRecords = [
    rowHeader(0),
    brt(BRT.CELL_RK, cell(0, DATE_XF), rk(45351)),
    numberCell(1, 45351.5, CUSTOM_DATE_XF),
    numberCell(2, 12.5, CUSTOM_NUMBER_XF),
    stringCell(3, 'text', TEXT_XF),
    numberCell(4, 3, 0),
    numberCell(5, 4, 77),
  ];

  it('detects dates from built-in and custom formats and keeps custom format codes', () => {
    const sheet = readSheet(dateRecords, { styles: formatStyles() });
    const [date, dateTime, number, text, plain, unknownStyle] = sheet.data[0];
    expect(date.type).toBe('date');
    expect(date.value).toEqual(new Date(2024, 1, 29));
    expect(dateTime.value).toEqual(new Date(2024, 1, 29, 12));
    expect(number).toMatchObject({ type: 'number', value: 12.5 });
    expect(text).toMatchObject({ type: 'string', value: 'text' });
    expect(plain.value).toBe(3);
    expect(unknownStyle.value).toBe(4);
    expect(sheet.styles).toEqual({
      '0-1': { numberFormat: 'dd/mm/yyyy hh:mm' },
      '0-2': { numberFormat: '0.000 "kg"' },
      '0-3': { numberFormat: '@' },
    });
  });

  it('reads the 1904 date system', () => {
    const bytes = buildXlsb({
      workbook: workbookBin([{ name: 'Sheet1', relationship: 'rId1' }], { flags: 1 }),
      sheetParts: [sheetBin(dateRecords)],
      styles: formatStyles(),
    });
    const workbook = parseXlsb(bytes);
    expect(workbook.date1904).toBe(true);
    expect(workbook.sheets[0].data[0][0].value).toEqual(new Date(2028, 2, 1));
  });

  it('reads numbers without styles when styles.bin is missing', () => {
    const sheet = readSheet(dateRecords);
    expect(sheet.data[0][0]).toMatchObject({ type: 'number', value: 45351 });
    expect(sheet.styles).toBeUndefined();
  });

  it('ignores style XFs and keeps a date that is out of range as a number', () => {
    const sheet = readSheet([rowHeader(0), numberCell(0, 1e300, 0)], {
      styles: stylesBin([], [14], [49]),
    });
    expect(sheet.data[0][0]).toMatchObject({ type: 'number', value: 1e300 });
  });
});

describe('parseXlsb layout', () => {
  it('reads row heights, hidden rows and outline levels', () => {
    const sheet = readSheet([
      rowHeader(0, { twips: 600, flags: 0x20 }),
      numberCell(0, 1),
      rowHeader(1, { flags: 0x10 | 0x02 }),
      rowHeader(2, { twips: 0, flags: 0x20 }),
      rowHeader(3, { twips: 9000, flags: 0x20 }),
      rowHeader(4, { twips: 450 }),
    ]);
    expect(sheet.rowHeights).toEqual({ 0: 30 });
    expect(sheet.hiddenRows).toEqual([1]);
    expect(sheet.rowOutlineLevels).toEqual({ 1: 2 });
  });

  it('reads column widths, hidden columns and outline levels', () => {
    const colInfo = (first: number, last: number, width: number, flags: number) =>
      brt(BRT.COL_INFO, u32(first), u32(last), u32(width * 256), u32(0), u16(flags));
    const sheet = parseXlsb(
      buildXlsb({
        sheetParts: [
          sheetBin(
            [
              colInfo(0, 0, 20, 2),
              colInfo(1, 2, 12.5, 3),
              colInfo(2, 4, 9, 0x0202),
              colInfo(5, 5, 9, 0x0100),
              colInfo(6, 6, 300, 0),
              colInfo(7, 0xffffffff, 8, 0),
              colInfo(3, 3, 50, 0),
            ],
            { data: false }
          ),
        ],
      })
    ).sheets[0];
    expect(sheet.columnWidths?.slice(0, 8)).toEqual([
      20,
      12.5,
      12.5,
      9,
      9,
      undefined,
      undefined,
      8,
    ]);
    expect(sheet.columnWidths).toHaveLength(16384);
    expect(sheet.hiddenColumns).toEqual([1, 2]);
    expect(sheet.columnOutlineLevels).toEqual({ 3: 2, 4: 2, 5: 1 });
    expect(sheet.data).toEqual([]);
  });

  it('reads merged ranges and skips the ones outside the grid', () => {
    const merge = (r1: number, r2: number, c1: number, c2: number) =>
      brt(BRT.MERGE_CELL, u32(r1), u32(r2), u32(c1), u32(c2));
    const sheet = readSheet([
      merge(0, 1, 0, 2),
      merge(4, 4, 3, 3),
      merge(2, 1, 0, 0),
      merge(0, 0, 3, 1),
      merge(0, 1048576, 0, 0),
      merge(0, 0, 0, 16384),
    ]);
    expect(sheet.mergeCells).toEqual(['A1:C2', 'D5:D5']);
  });

  const pane = (columns: number, rows: number, flags: number) =>
    brt(BRT.PANE, f64(columns), f64(rows), u32(rows), u32(columns), u32(0), [flags]);

  it.each([
    ['frozen rows and columns', pane(2, 1, 3), { row: 1, col: 2 }],
    ['frozen rows', pane(0, 3, 3), { row: 3 }],
    ['frozen columns flagged without split', pane(1, 0, 2), { col: 1 }],
    ['frozen columns flagged with split', pane(4, 0, 1), { col: 4 }],
    ['a split that is not frozen', pane(1200, 900, 0), undefined],
    ['a frozen pane of zero cells', pane(0, 0, 3), undefined],
    ['a frozen pane outside the grid', pane(20000, 2e6, 3), undefined],
    ['a frozen pane of a fraction of a cell', pane(1.5, 0, 3), undefined],
  ])('reads %s', (_, record, expected) => {
    expect(readSheet([record, pane(5, 5, 3)]).freezePane).toEqual(expected);
  });

  it('reads hidden and very hidden sheets and skips sheets that are not worksheets', () => {
    const workbook = parseXlsb(
      buildXlsb({
        sheets: [
          { name: 'Visible' },
          { name: 'Hidden', state: 1 },
          { name: 'Chart', relationship: 'rIdChart' },
          { name: 'VeryHidden', state: 2 },
        ],
        sheetParts: [sheetBin([]), sheetBin([]), sheetBin([]), sheetBin([])],
        relationships: relationshipsXml([
          ['rId1', 'worksheet', 'worksheets/sheet1.bin'],
          ['rId2', 'worksheet', '/xl/worksheets/sheet2.bin'],
          ['rIdChart', 'chartsheet', 'chartsheets/sheet1.bin'],
          ['rId4', 'worksheet', 'worksheets/sheet4.bin'],
        ]),
      })
    );
    expect(workbook.sheets.map(sheet => [sheet.name, sheet.state])).toEqual([
      ['Visible', undefined],
      ['Hidden', 'hidden'],
      ['VeryHidden', 'veryHidden'],
    ]);
    expect(workbook.metadata).toEqual({});
  });

  it('finds sheets, styles and strings by their default paths when the relationships are missing', () => {
    const workbook = parseXlsb(
      buildXlsb({
        sheets: [{ name: 'One', relationship: 'rIdMissing', tabId: 1 }],
        sheetParts: [
          sheetBin([rowHeader(0), brt(BRT.CELL_SHARED_STRING, cell(0, DATE_XF), u32(0))]),
        ],
        relationships: null,
        styles: formatStyles(),
        strings: sstBin([richString('found')]),
      })
    );
    expect(workbook.sheets[0].data[0][0].value).toBe('found');
  });

  it('decodes entities in relationship targets and follows other part names', () => {
    const workbook = parseXlsb(
      buildXlsb({
        sheetParts: [],
        relationships:
          '<Relationships><Relationship Target="worksheets/a&amp;b&#46;bin" Id=\'rId1\' Type="http://x/worksheet"/>' +
          '<r:Relationship Id="s" Type="http://x/sharedStrings" Target="&#x73;trings.bin"/>' +
          '<Relationship Id="bad" Type="http://x/styles" Target="&#99999999;&#0;&bogus;"/></Relationships>',
        extra: {
          'xl/worksheets/a&b.bin': sheetBin([
            rowHeader(0),
            brt(BRT.CELL_SHARED_STRING, cell(0), u32(0)),
          ]),
          'xl/strings.bin': sstBin([richString('renamed')]),
        },
      })
    );
    expect(workbook.sheets[0].data[0][0].value).toBe('renamed');
  });
});

describe('parseXlsb inputs and errors', () => {
  const bytes = createXlsbBuffer([{ data: [['a', 1]] }]);

  it('reads an ArrayBuffer, a Blob and a File', async () => {
    expect(valuesOf(parseXlsb(bytes.slice().buffer).sheets[0])).toEqual([['a', 1]]);
    expect(valuesOf((await parseXlsbFromFile(new Blob([bytes]))).sheets[0])).toEqual([['a', 1]]);
    expect(valuesOf((await parseXlsbFromFile(new File([bytes], 'a.xlsb'))).sheets[0])).toEqual([
      ['a', 1],
    ]);
  });

  it('rejects input that is not bytes', async () => {
    expect(failureOf(() => parseXlsb('a' as unknown as Uint8Array)).code).toBe('INVALID_INPUT');
    await expect(parseXlsbFromFile({} as Blob)).rejects.toMatchObject({ code: 'INVALID_INPUT' });
    expect(failureOf(() => parseXlsb(bytes, { maxCells: -1 })).code).toBe('INVALID_INPUT');
  });

  it('points an .xlsx at parseExcel', () => {
    const error = failureOf(() => parseXlsb(createExcelFileBuffer([['a']])));
    expect(error.code).toBe('INVALID_FILE');
    expect(error.message).toMatch(/\.xlsx workbook, not an \.xlsb\. Read it with parseExcel/);
  });

  it.each([
    ['a file that is not a ZIP', new TextEncoder().encode('not a zip')],
    ['a ZIP without a workbook', zipSync({ 'a.txt': strToU8('a') })],
    [
      'a workbook that does not start with BrtBeginBook',
      buildXlsb({ workbook: brt(BRT.END_BOOK) }),
    ],
    ['an empty workbook part', buildXlsb({ workbook: new Uint8Array(0) })],
    [
      'a sheet whose part is missing',
      buildXlsb({ sheets: [{ name: 'Gone' }], sheetParts: [], relationships: null }),
    ],
    [
      'a record type of three bytes',
      buildXlsb({ sheetParts: [new Uint8Array([0x81, 0x81, 0x01, 0])] }),
    ],
    [
      'a record size of five bytes',
      buildXlsb({ sheetParts: [new Uint8Array([0x01, 0x80, 0x80, 0x80, 0x80, 0x01])] }),
    ],
    ['a truncated record header', buildXlsb({ sheetParts: [new Uint8Array([0x81])] })],
    ['a truncated record size', buildXlsb({ sheetParts: [new Uint8Array([0x01, 0x80])] })],
    [
      'a record that runs past its part',
      buildXlsb({ sheetParts: [new Uint8Array([0x01, 0x10, 0])] }),
    ],
    ['a cell before any row header', buildXlsb({ sheetParts: [sheetBin([numberCell(0, 1)])] })],
    ['a short row header', buildXlsb({ sheetParts: [sheetBin([brt(BRT.ROW_HEADER, u32(0))])] })],
    [
      'a short cell record',
      buildXlsb({ sheetParts: [sheetBin([rowHeader(0), brt(BRT.CELL_REAL, cell(0))])] }),
    ],
    ['a row outside the grid', buildXlsb({ sheetParts: [sheetBin([rowHeader(1048576)])] })],
    [
      'a cell outside the grid',
      buildXlsb({ sheetParts: [sheetBin([rowHeader(0), numberCell(16384, 1)])] }),
    ],
    [
      'a string longer than its record',
      buildXlsb({
        sheetParts: [sheetBin([rowHeader(0), brt(BRT.CELL_STRING, cell(0), u32(50), [0x41, 0])])],
      }),
    ],
    [
      'a string length cut off by its record',
      buildXlsb({
        sheetParts: [sheetBin([rowHeader(0), brt(BRT.CELL_RICH_STRING, cell(0), [0, 1, 0, 0, 0])])],
      }),
    ],
    ['a short merge record', buildXlsb({ sheetParts: [sheetBin([brt(BRT.MERGE_CELL, u32(0))])] })],
    ['a short column record', buildXlsb({ sheetParts: [sheetBin([brt(BRT.COL_INFO, u32(0))])] })],
    ['a short pane record', buildXlsb({ sheetParts: [sheetBin([brt(BRT.PANE, u32(0))])] })],
    [
      'a short sheet entry',
      buildXlsb({ workbook: concat([brt(BRT.BEGIN_BOOK), brt(BRT.BUNDLE_SH, u32(0))]) }),
    ],
    [
      'a short workbook properties record',
      buildXlsb({ workbook: concat([brt(BRT.BEGIN_BOOK), brt(BRT.WB_PROP, [1])]) }),
    ],
    ['a short number format', buildXlsb({ styles: brt(BRT.FMT, u16(164)) })],
    [
      'a short cell XF',
      buildXlsb({ styles: concat([brt(BRT.BEGIN_CELL_XFS, u32(1)), brt(BRT.XF, u16(0))]) }),
    ],
    ['a short shared string', buildXlsb({ strings: brt(BRT.SST_ITEM, [0]) })],
  ])('throws INVALID_FILE for %s', (_, input) => {
    const error = failureOf(() => parseXlsb(input));
    expect(error.code).toBe('INVALID_FILE');
    expect(error.message).toMatch(/^Failed to parse \.xlsb file: /);
    expect(error).toBeInstanceOf(ExcelBridgeError);
  });

  it('reads records with long types and sizes', () => {
    const padding = brt(0x0fff, new Uint8Array(20000));
    const sheet = readSheet([padding, rowHeader(0), stringCell(0, 'x'.repeat(10000))]);
    expect((sheet.data[0][0].value as string).length).toBe(10000);
  });
});

describe('parseXlsb limits', () => {
  const sheets = (count: number) =>
    buildXlsb({
      sheets: Array.from({ length: count }, (_, index) => ({ name: `S${index}` })),
      sheetParts: Array.from({ length: count }, () =>
        sheetBin([rowHeader(0), numberCell(0, 1), numberCell(9, 2)])
      ),
    });

  it('applies maxSheets', () => {
    expect(parseXlsb(sheets(3), { maxSheets: 3 }).sheets).toHaveLength(3);
    const error = failureOf(() => parseXlsb(sheets(3), { maxSheets: 2 }));
    expect(error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxSheets' });
  });

  it('applies maxCells across sheets, counting the cells that pad rows', () => {
    expect(parseXlsb(sheets(2), { maxCells: 20 }).sheets).toHaveLength(2);
    const error = failureOf(() => parseXlsb(sheets(2), { maxCells: 19 }));
    expect(error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxCells' });
    expect(error.message).toMatch(/over the limit maxCells of 19/);
  });

  it('applies maxPartBytes and maxTotalBytes', () => {
    const big = buildXlsb({
      sheetParts: [sheetBin([rowHeader(0), stringCell(0, 'x'.repeat(5000))])],
    });
    expect(failureOf(() => parseXlsb(big, { maxPartBytes: 5000 }))).toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxPartBytes',
    });
    expect(failureOf(() => parseXlsb(big, { maxTotalBytes: 6000 }))).toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxTotalBytes',
    });
    expect(parseXlsb(big, { maxPartBytes: 20000, maxTotalBytes: 30000 }).sheets).toHaveLength(1);
  });
});

const BINARY_MAIN = 'application/vnd.ms-excel.sheet.binary.macroEnabled.main';

describe('detectSpreadsheetFormat with .xlsb', () => {
  it.each([
    ['an .xlsb from excel-bridge', createXlsbBuffer([{ data: [['a']] }]), 'xlsb'],
    ['an .xlsb with a stored content types part', buildXlsb(), 'xlsb'],
    ['an .xlsb with a deflated content types part', buildXlsb({ level: 6 }), 'xlsb'],
    ['an .xlsx', createExcelFileBuffer([['a']]), 'xlsx'],
    ['a ZIP without content types', zipSync({ 'a.txt': strToU8('a') }), 'xlsx'],
    [
      'a ZIP whose content types part is too large to check',
      zipSync({ '[Content_Types].xml': strToU8(' '.repeat(1_048_577)) }),
      'xlsx',
    ],
    ['a truncated ZIP', createXlsbBuffer([{ data: [['a']] }]).subarray(0, 40), 'xlsx'],
    [
      'an .xlsx from SheetJS, which maps the .bin extension to a binary workbook',
      fixture('sheetjs-values.xlsx'),
      'xlsx',
    ],
    [
      'a package whose .bin part overrides the default content type',
      zipSync({
        '[Content_Types].xml': strToU8(
          `<Types><Default Extension="bin" ContentType="${BINARY_MAIN}"/><Override PartName="/xl/printer.bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/></Types>`
        ),
        'xl/printer.bin': new Uint8Array(1),
      }),
      'xlsx',
    ],
    [
      'a package that names its binary workbook in an override',
      zipSync({
        '[Content_Types].xml': strToU8(
          `<ct:Types><ct:Override ContentType='${BINARY_MAIN.toUpperCase()}' PartName='/XL/Book.BIN'/></ct:Types>`
        ),
        'xl/book.bin': new Uint8Array(1),
      }),
      'xlsb',
    ],
  ])('says %s is %s', (_, bytes, format) => {
    expect(detectSpreadsheetFormat(bytes)).toBe(format);
  });
});
