import { describe, expect, it } from 'vitest';
import {
  ExcelBridgeError,
  ODS_CONTENT_TYPE,
  createExcelFileBuffer,
  createOdsBuffer,
  detectSpreadsheetFormat,
  isExcelBridgeError,
  parseXls,
  parseXlsFromFile,
} from '../src';
import type { ParsedSheet } from '../src';
import {
  BIFF5,
  CHART,
  GLOBALS,
  RECORD,
  boolErrRecord,
  bof,
  buildCompoundFile,
  buildWorkbookStream,
  buildXls,
  characters,
  colInfoRecord,
  concat,
  continued,
  eof,
  formatRecord,
  formulaRecord,
  formulaResult,
  labelRecord,
  labelSstRecord,
  mergedCellsRecord,
  mulRkRecord,
  numberRecord,
  paneRecord,
  record,
  rkFloat,
  rkInteger,
  rkRecord,
  rowRecord,
  sstRecords,
  styleXfs,
  u16,
  u32,
  unicodeString,
  window2Record,
  writeUint32,
  xfRecord,
} from './helpers/xls';
import type { Bytes, SheetSpec } from './helpers/xls';

const DATE_XF = 16;
const CUSTOM_DATE_XF = 17;
const CUSTOM_NUMBER_XF = 18;
const NAMED_DATE_XF = 19;

const formatGlobals = () => [
  formatRecord(164, 'dd/mm/yyyy hh:mm'),
  formatRecord(165, '0.000 "kg"'),
  ...styleXfs(),
  xfRecord(14),
  xfRecord(164),
  xfRecord(165),
  xfRecord(15),
];

const readSheet = (records: Uint8Array[], globals: Uint8Array[] = []): ParsedSheet =>
  parseXls(buildXls({ globals, sheets: [{ name: 'Sheet1', records }] })).sheets[0];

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

const sharedStrings = (uniqueCount: number, segments: Bytes[]) =>
  continued(RECORD.SST, [
    concat([u32(uniqueCount), u32(uniqueCount), segments[0]]),
    ...segments.slice(1),
  ]);

const readStrings = (sst: Uint8Array[], count: number) =>
  valuesOf(
    readSheet(
      Array.from({ length: count }, (_, index) => labelSstRecord(index, 0, index)),
      sst
    )
  ).map(row => row[0]);

describe('compound file container', () => {
  const stream = buildWorkbookStream({
    sheets: [{ name: 'Data', records: [numberRecord(0, 0, 7)] }],
  });
  const largeStream = buildWorkbookStream({
    sheets: [
      {
        name: 'Data',
        records: Array.from({ length: 400 }, (_, index) => numberRecord(index, 0, index)),
      },
    ],
  });

  it.each([3, 4] as const)(
    'reads version %i files from the mini stream and from sectors',
    version => {
      const small = buildCompoundFile([{ name: 'Workbook', bytes: stream }], { version });
      const large = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }], { version });
      expect(stream.length).toBeLessThan(4096);
      expect(largeStream.length).toBeGreaterThanOrEqual(4096);
      expect(parseXls(small.bytes).sheets[0].data[0][0].value).toBe(7);
      expect(parseXls(large.bytes).sheets[0].data[399][0].value).toBe(399);
    }
  );

  it('follows FAT sector numbers that are stored in DIFAT sectors', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }], {
      headerFatSlots: 0,
    });
    expect(file.difatSectors.length).toBeGreaterThan(0);
    expect(parseXls(file.bytes).sheets[0].data).toHaveLength(400);
  });

  it('reads a file with more than 109 FAT sectors', () => {
    const records = Array.from({ length: 1800 }, (_, index) =>
      record(RECORD.DIMENSIONS, new Array(4096).fill(index & 0xff))
    );
    const bytes = buildWorkbookStream({
      sheets: [{ name: 'Big', records: [...records, numberRecord(0, 0, 1)] }],
    });
    const file = buildCompoundFile([{ name: 'Workbook', bytes }]);
    expect(file.fatSectors.length).toBeGreaterThan(109);
    expect(file.difatSectors.length).toBeGreaterThan(0);
    expect(parseXls(file.bytes).sheets[0].data[0][0].value).toBe(1);
  });

  it('finds the Workbook stream through left siblings and in upper case', () => {
    const file = buildCompoundFile(
      [
        { name: 'Other', bytes: new Uint8Array(10) },
        { name: 'WORKBOOK', bytes: stream },
      ],
      { siblings: 'left' }
    );
    expect(parseXls(file.bytes).sheets[0].name).toBe('Data');
  });

  it('reads the root Workbook stream, not one embedded in a storage', () => {
    const embedded = buildWorkbookStream({ sheets: [{ name: 'Embedded', records: [] }] });
    const file = buildCompoundFile([
      { name: 'MBD0001', children: [{ name: 'Workbook', bytes: embedded }] },
      { name: 'Workbook', bytes: stream },
    ]);
    expect(parseXls(file.bytes).sheets.map(sheet => sheet.name)).toEqual(['Data']);
  });

  it.each([
    ['an .xlsx file', createExcelFileBuffer([['a']]), /compound file signature is missing/],
    ['an empty file', new Uint8Array(0), /compound file signature is missing/],
  ])('rejects %s', (_, bytes, message) => {
    const error = failureOf(() => parseXls(bytes));
    expect(error.code).toBe('INVALID_FILE');
    expect(error.message).toMatch(message);
  });

  it('rejects an unsupported sector size', () => {
    const bytes = buildXls();
    bytes.set(u16(10), 0x1e);
    expect(failureOf(() => parseXls(bytes)).message).toMatch(/unsupported sector size/);
  });

  it('rejects a header that declares more FAT sectors than the file holds', () => {
    const bytes = buildXls();
    writeUint32(bytes, 0x2c, 100);
    expect(failureOf(() => parseXls(bytes)).message).toMatch(/more FAT sectors/);
  });

  it('rejects a DIFAT chain that loops', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }], {
      headerFatSlots: 0,
    });
    const [difat] = file.difatSectors;
    writeUint32(file.bytes, 0x2c, file.fatSectors.length + 1);
    writeUint32(file.bytes, file.sectorOffset(difat) + file.sectorSize - 4, difat);
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/DIFAT sector chain loops/);
  });

  it('rejects a DIFAT sector outside the file', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }], {
      headerFatSlots: 0,
    });
    writeUint32(file.bytes, 0x44, 50_000);
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/outside the file/);
  });

  it.each([
    ['loops', (start: number) => start],
    ['points at a free sector', () => 0xffffffff],
  ])('rejects a Workbook sector chain that %s', (_, next) => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }]);
    const start = file.streamStarts.Workbook;
    writeUint32(file.bytes, file.fatEntryOffset(start), next(start));
    const error = failureOf(() => parseXls(file.bytes));
    expect(error.code).toBe('INVALID_FILE');
    expect(error.message).toMatch(/sector chain of the Workbook is broken or loops/);
  });

  it('rejects a directory chain that loops', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: stream }]);
    writeUint32(file.bytes, file.fatEntryOffset(file.directoryStart), file.directoryStart);
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/directory is broken or loops/);
  });

  it('rejects a mini FAT chain that loops', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: stream }]);
    writeUint32(file.bytes, file.sectorOffset(file.miniFatStart), 0);
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/Workbook is broken or loops/);
  });

  it('rejects a file cut short inside the Workbook stream', () => {
    const { bytes } = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }]);
    const error = failureOf(() => parseXls(bytes.subarray(0, 3000)));
    expect(error.code).toBe('INVALID_FILE');
  });

  it('rejects a stream that claims more bytes than the file has', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }]);
    writeUint32(
      file.bytes,
      file.sectorOffset(file.directoryStart) + 128 + 0x78,
      file.bytes.length + 1
    );
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/larger than the file/);
  });

  it('rejects a mini stream that claims more bytes than the file has', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: stream }]);
    writeUint32(file.bytes, file.sectorOffset(file.directoryStart) + 0x78, file.bytes.length + 1);
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/larger than the file/);
  });

  it('rejects a stream shorter than its declared size', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }]);
    writeUint32(
      file.bytes,
      file.sectorOffset(file.directoryStart) + 128 + 0x78,
      largeStream.length + 600
    );
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/is truncated|broken or loops/);
  });

  it('checks the Workbook stream size against maxPartBytes and maxTotalBytes', () => {
    const { bytes } = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }]);
    const part = failureOf(() => parseXls(bytes, { maxPartBytes: 1000 }));
    expect(part).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxPartBytes' });
    expect(part.message).toMatch(/Workbook stream holds \d+ bytes/);
    expect(failureOf(() => parseXls(bytes, { maxTotalBytes: 1000 }))).toMatchObject({
      code: 'LIMIT_EXCEEDED',
      limit: 'maxTotalBytes',
    });
  });

  it('reads the high half of a version 4 stream size', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: largeStream }], { version: 4 });
    writeUint32(file.bytes, file.sectorOffset(file.directoryStart) + 128 + 0x7c, 1);
    expect(failureOf(() => parseXls(file.bytes))).toMatchObject({ limit: 'maxPartBytes' });
  });

  it('rejects a directory without a root entry', () => {
    const file = buildCompoundFile([{ name: 'Workbook', bytes: stream }]);
    file.bytes[file.sectorOffset(file.directoryStart) + 0x42] = 1;
    expect(failureOf(() => parseXls(file.bytes)).message).toMatch(/no root entry/);
  });

  it('rejects a compound file without a Workbook stream', () => {
    const { bytes } = buildCompoundFile([{ name: 'WordDocument', bytes: stream }]);
    const error = failureOf(() => parseXls(bytes));
    expect(error.code).toBe('INVALID_FILE');
    expect(error.message).toMatch(/no Workbook stream/);
  });

  it.each([
    ['Book', /Excel 5\.0\/95 workbook \(BIFF5\)/],
    ['EncryptedPackage', /protected with a password/],
  ])('says a %s stream is not supported', (name, message) => {
    const { bytes } = buildCompoundFile([{ name, bytes: stream }]);
    const error = failureOf(() => parseXls(bytes));
    expect(error.code).toBe('UNSUPPORTED');
    expect(error.message).toMatch(message);
  });
});

describe('BIFF8 workbook globals', () => {
  it('reads the sheets in order with their visibility', () => {
    const sheets: SheetSpec[] = [
      { name: 'Visible', records: [numberRecord(0, 0, 1)] },
      { name: 'Hidden', visibility: 1, records: [numberRecord(0, 0, 2)] },
      { name: 'Very hidden', visibility: 2, records: [numberRecord(0, 0, 3)] },
      { name: '日本', visibility: 3, records: [] },
    ];
    const workbook = parseXls(buildXls({ sheets }));
    expect(workbook.sheets.map(sheet => [sheet.name, sheet.state])).toEqual([
      ['Visible', undefined],
      ['Hidden', 'hidden'],
      ['Very hidden', 'veryHidden'],
      ['日本', undefined],
    ]);
    expect(workbook.sheets[1]).not.toHaveProperty('state', undefined);
    expect(workbook.sheets[0]).not.toHaveProperty('state');
  });

  it('skips chart and macro sheets', () => {
    const workbook = parseXls(
      buildXls({
        sheets: [
          { name: 'Chart', sheetType: 2, substream: CHART, records: [] },
          { name: 'Macro', sheetType: 1, records: [] },
          { name: 'Embedded chart sheet', substream: CHART, records: [numberRecord(0, 0, 1)] },
          { name: 'Data', records: [numberRecord(0, 0, 9)] },
        ],
      })
    );
    expect(workbook.sheets.map(sheet => sheet.name)).toEqual(['Data']);
  });

  it('ignores records it does not use, such as CODEPAGE', () => {
    const sheet = readSheet([numberRecord(0, 0, 1)], [record(RECORD.CODEPAGE, u16(1200))]);
    expect(sheet.data[0][0].value).toBe(1);
  });

  it('rejects sheets that point at the same records', () => {
    const stream = buildWorkbookStream({
      sheets: [
        {
          name: 'One',
          records: Array.from({ length: 50 }, (_, index) => numberRecord(index, 0, index)),
        },
        { name: 'Two', records: [] },
      ],
    });
    const boundSheets: number[] = [];
    for (let offset = 0; boundSheets.length < 2;) {
      const type = stream[offset] | (stream[offset + 1] << 8);
      if (type === RECORD.BOUNDSHEET) boundSheets.push(offset + 4);
      offset += 4 + (stream[offset + 2] | (stream[offset + 3] << 8));
    }
    stream.copyWithin(boundSheets[1], boundSheets[0], boundSheets[0] + 4);
    const { bytes } = buildCompoundFile([{ name: 'Workbook', bytes: stream }]);
    expect(failureOf(() => parseXls(bytes)).message).toMatch(/point at the same records/);
  });

  it('caps the number of sheets with maxSheets', () => {
    const bytes = buildXls({ sheets: ['a', 'b', 'c'].map(name => ({ name, records: [] })) });
    expect(parseXls(bytes, { maxSheets: 3 }).sheets).toHaveLength(3);
    const error = failureOf(() => parseXls(bytes, { maxSheets: 2 }));
    expect(error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxSheets' });
  });

  it('says BIFF5 workbooks are not supported', () => {
    const error = failureOf(() => parseXls(buildXls({ version: BIFF5 })));
    expect(error.code).toBe('UNSUPPORTED');
    expect(error.message).toMatch(/BIFF5/);
  });

  it('says encrypted workbooks are not supported', () => {
    const error = failureOf(() =>
      parseXls(buildXls({ globals: [record(RECORD.FILEPASS, u16(1))] }))
    );
    expect(error.code).toBe('UNSUPPORTED');
    expect(error.message).toMatch(/encrypted with a password/);
  });

  it.each([
    [
      'an unknown BIFF version',
      buildWorkbookStream({ version: 0x0700 }),
      /Unknown BIFF version 0x700/,
    ],
    ['a stream that does not start with BOF', concat([eof()]), /does not start with a BOF record/],
    [
      'globals of the wrong substream type',
      concat([bof(0x0010), eof()]),
      /does not start with the workbook globals/,
    ],
    [
      'globals without an EOF record',
      buildWorkbookStream({ sheets: [], withoutEof: true }),
      /globals end without an EOF record/,
    ],
    [
      'a record that runs past the end of the stream',
      concat([bof(GLOBALS), u16(RECORD.DATEMODE), u16(40), u16(1)]),
      /runs past the end of the Workbook stream/,
    ],
    [
      'a record that is too short',
      concat([bof(GLOBALS), record(RECORD.BOUNDSHEET, [1, 2]), eof()]),
      /record of type 0x85 is too short/,
    ],
    [
      'a sheet offset that does not point at a BOF record',
      buildWorkbookStream({ sheets: [{ name: 'Lost', offset: 0x14, records: [] }] }),
      /does not start with a BOF record/,
    ],
  ])('rejects %s', (_, stream, message) => {
    const { bytes } = buildCompoundFile([{ name: 'Workbook', bytes: stream }]);
    const error = failureOf(() => parseXls(bytes));
    expect(error.code).toBe('INVALID_FILE');
    expect(error.message).toMatch(message);
  });
});

describe('BIFF8 cell records', () => {
  it('reads NUMBER cells and turns NaN and infinities into #NUM!', () => {
    const sheet = readSheet([
      numberRecord(0, 0, 3.14159265358979),
      numberRecord(0, 1, -0.001),
      numberRecord(1, 0, Number.NaN),
      numberRecord(1, 1, Number.POSITIVE_INFINITY),
    ]);
    expect(valuesOf(sheet)).toEqual([
      [3.14159265358979, -0.001],
      ['#NUM!', '#NUM!'],
    ]);
    expect(sheet.data[1][0].type).toBe('error');
  });

  it.each([
    ['an integer', rkInteger(42), 42],
    ['a negative integer', rkInteger(-17), -17],
    ['the largest integer', rkInteger(536870911), 536870911],
    ['an integer divided by 100', rkInteger(1234, true), 12.34],
    ['a float', rkFloat(0.5), 0.5],
    ['a float divided by 100', rkFloat(150, true), 1.5],
    ['a negative float', rkFloat(-2.25), -2.25],
    ['the literal 0x3FF00000', 0x3ff00000, 1],
    ['the literal 0x3FF00001', 0x3ff00001, 0.01],
    ['the literal 0xFFFFFFFE', 0xfffffffe, -1],
  ])('reads an RK cell that holds %s', (_, rk, expected) => {
    expect(readSheet([rkRecord(0, 0, rk)]).data[0][0]).toEqual({
      coordinate: 'A1',
      rowIndex: 0,
      columnIndex: 0,
      type: 'number',
      value: expected,
    });
  });

  it('reads MULRK cells with their own formats', () => {
    const sheet = readSheet(
      [
        mulRkRecord(2, 1, [
          [15, rkInteger(1)],
          [CUSTOM_NUMBER_XF, rkInteger(250, true)],
          [DATE_XF, rkInteger(45351)],
          [15, rkFloat(-0.5)],
        ]),
      ],
      formatGlobals()
    );
    expect(sheet.data[2].map(cell => [cell.coordinate, cell.type, cell.value])).toEqual([
      ['A3', 'empty', null],
      ['B3', 'number', 1],
      ['C3', 'number', 2.5],
      ['D3', 'date', new Date(2024, 1, 29)],
      ['E3', 'number', -0.5],
    ]);
    expect(sheet.styles).toEqual({ '2-2': { numberFormat: '0.000 "kg"' } });
  });

  it('reads LABEL and RSTRING cells, compressed and in UTF-16', () => {
    const sheet = readSheet([
      labelRecord(0, 0, 'plain'),
      labelRecord(0, 1, 'café', 15, false),
      labelRecord(0, 2, 'café', 15, true),
      labelRecord(0, 3, '😀 日本語'),
      record(RECORD.RSTRING, u16(1), u16(0), u16(15), unicodeString('rich'), u16(1), [0, 0, 1, 0]),
      labelRecord(2, 0, ''),
    ]);
    expect(valuesOf(sheet)).toEqual([['plain', 'café', 'café', '😀 日本語'], ['rich'], ['']]);
  });

  it('reads booleans and every error code', () => {
    const codes = [0x00, 0x07, 0x0f, 0x17, 0x1d, 0x24, 0x2a, 0x2b, 0x99];
    const sheet = readSheet([
      boolErrRecord(0, 0, 1, false),
      boolErrRecord(0, 1, 0, false),
      ...codes.map((code, index) => boolErrRecord(1, index, code, true)),
    ]);
    expect(valuesOf(sheet)).toEqual([
      [true, false],
      ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#N/A'],
    ]);
    expect(sheet.data[1].every(cell => cell.type === 'error')).toBe(true);
  });

  it('reads the cached results of FORMULA records', () => {
    const sheet = readSheet(
      [
        formulaRecord(0, 0, formulaResult.number(84)),
        formulaRecord(0, 1, formulaResult.number(45351), DATE_XF),
        formulaRecord(0, 2, formulaResult.string()),
        record(RECORD.STRING, unicodeString('integer-x')),
        formulaRecord(0, 3, formulaResult.emptyString()),
        formulaRecord(0, 4, formulaResult.boolean(true)),
        formulaRecord(0, 5, formulaResult.boolean(false)),
        formulaRecord(0, 6, formulaResult.error(0x07)),
        formulaRecord(0, 7, formulaResult.unknown()),
        formulaRecord(0, 8, formulaResult.string()),
        numberRecord(0, 9, 1),
        record(RECORD.STRING, unicodeString('belongs to I1')),
        record(RECORD.STRING, unicodeString('orphan')),
      ],
      formatGlobals()
    );
    expect(sheet.data[0].map(cell => [cell.type, cell.value])).toEqual([
      ['number', 84],
      ['date', new Date(2024, 1, 29)],
      ['string', 'integer-x'],
      ['string', ''],
      ['boolean', true],
      ['boolean', false],
      ['error', '#DIV/0!'],
      ['empty', null],
      ['string', 'belongs to I1'],
      ['number', 1],
    ]);
    expect(sheet.data[0].map(cell => cell.formula)).toEqual([
      '1',
      '1',
      '1',
      '1',
      '1',
      '1',
      '1',
      undefined,
      '1',
      undefined,
    ]);
  });

  it('reads a formula string result that continues in CONTINUE records', () => {
    const text = 'z'.repeat(5000) + '日本'.repeat(2000);
    const header = [...u16(text.length), 0];
    const compressed = characters('z'.repeat(5000), false);
    const wide = characters('日本'.repeat(2000), true);
    const sheet = readSheet([
      formulaRecord(0, 0, formulaResult.string()),
      ...continued(RECORD.STRING, [
        [...header, ...compressed.slice(0, 4000)],
        [0, ...compressed.slice(4000)],
        [1, ...wide.slice(0, 6000)],
        [1, ...wide.slice(6000)],
      ]),
    ]);
    expect(sheet.data[0][0].value).toBe(text);
  });

  it('skips BLANK and MULBLANK records', () => {
    const sheet = readSheet([
      record(RECORD.BLANK, u16(0), u16(0), u16(15)),
      record(RECORD.MULBLANK, u16(1), u16(0), u16(15), u16(15), u16(15), u16(2)),
      numberRecord(3, 1, 5),
    ]);
    expect(sheet.data.length).toBe(4);
    expect(0 in sheet.data).toBe(false);
    expect(1 in sheet.data).toBe(false);
    expect(valuesOf(sheet)[3]).toEqual([null, 5]);
  });

  it('pads rows with empty cells and keeps the last value of a repeated cell', () => {
    const sheet = readSheet([numberRecord(0, 2, 1), numberRecord(0, 0, 2), numberRecord(0, 2, 3)]);
    expect(sheet.data[0]).toEqual([
      { coordinate: 'A1', rowIndex: 0, columnIndex: 0, type: 'number', value: 2 },
      { coordinate: 'B1', rowIndex: 0, columnIndex: 1, type: 'empty', value: null },
      { coordinate: 'C1', rowIndex: 0, columnIndex: 2, type: 'number', value: 3 },
    ]);
  });

  it('ignores the records of a chart embedded in the sheet', () => {
    const sheet = readSheet([
      numberRecord(0, 0, 1),
      bof(CHART),
      numberRecord(5, 5, 99),
      bof(CHART),
      eof(),
      eof(),
      numberRecord(0, 1, 2),
    ]);
    expect(valuesOf(sheet)).toEqual([[1, 2]]);
  });

  it('reads a sheet whose substream ends without EOF', () => {
    const stream = buildWorkbookStream({
      sheets: [{ name: 'Open', rawSubstream: concat([bof(0x0010), numberRecord(0, 0, 4)]) }],
    });
    const { bytes } = buildCompoundFile([{ name: 'Workbook', bytes: stream }]);
    expect(parseXls(bytes).sheets[0].data[0][0].value).toBe(4);
  });

  it('rejects a cell beyond column IV', () => {
    expect(failureOf(() => readSheet([numberRecord(0, 256, 1)])).message).toMatch(
      /column 257 is outside the \.xls grid/
    );
    expect(
      failureOf(() =>
        readSheet([
          mulRkRecord(0, 254, [
            [15, 2],
            [15, 2],
            [15, 2],
          ]),
        ])
      ).code
    ).toBe('INVALID_FILE');
  });

  it('counts padded cells against maxCells', () => {
    const records = [numberRecord(0, 200, 1)];
    expect(
      parseXls(buildXls({ sheets: [{ name: 'S', records }] }), { maxCells: 201 }).sheets
    ).toHaveLength(1);
    const error = failureOf(() =>
      parseXls(buildXls({ sheets: [{ name: 'S', records }] }), { maxCells: 200 })
    );
    expect(error).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxCells' });
    expect(error.message).toMatch(/at least 201 cells/);
  });

  it('counts cells across sheets against maxCells', () => {
    const bytes = buildXls({
      sheets: [
        { name: 'One', records: [numberRecord(0, 2, 1)] },
        { name: 'Two', records: [numberRecord(0, 2, 1)] },
      ],
    });
    expect(failureOf(() => parseXls(bytes, { maxCells: 5 }))).toMatchObject({ limit: 'maxCells' });
  });
});

describe('BIFF8 number formats and dates', () => {
  it('turns numbers with a date format into dates and keeps the custom format', () => {
    const sheet = readSheet(
      [
        numberRecord(0, 0, 45351, DATE_XF),
        numberRecord(0, 1, 45352.5729166667, CUSTOM_DATE_XF),
        numberRecord(0, 2, 12.5, CUSTOM_NUMBER_XF),
        numberRecord(0, 3, 45351, NAMED_DATE_XF),
        numberRecord(0, 4, 45351, 300),
        rkRecord(0, 5, rkInteger(1), CUSTOM_DATE_XF),
      ],
      formatGlobals()
    );
    expect(sheet.data[0].map(cell => cell.type)).toEqual([
      'date',
      'date',
      'number',
      'date',
      'number',
      'date',
    ]);
    expect(sheet.data[0][1].value).toEqual(new Date(2024, 2, 1, 13, 45));
    expect(sheet.data[0][5].value).toEqual(new Date(1900, 0, 1));
    expect(sheet.styles).toEqual({
      '0-1': { numberFormat: 'dd/mm/yyyy hh:mm' },
      '0-2': { numberFormat: '0.000 "kg"' },
      '0-3': { numberFormat: 'd-mmm-yy' },
      '0-5': { numberFormat: 'dd/mm/yyyy hh:mm' },
    });
  });

  it('reads dates in the 1904 date system', () => {
    const sheet = readSheet(
      [numberRecord(0, 0, 43889, DATE_XF), numberRecord(0, 1, 0, DATE_XF)],
      [record(RECORD.DATEMODE, u16(1)), ...formatGlobals()]
    );
    expect(valuesOf(sheet)).toEqual([[new Date(2024, 1, 29), new Date(1904, 0, 1)]]);
  });

  it('keeps a number whose date would be out of range', () => {
    const sheet = readSheet([numberRecord(0, 0, 1e20, DATE_XF)], formatGlobals());
    expect(sheet.data[0][0]).toMatchObject({ type: 'number', value: 1e20 });
  });
});

describe('BIFF8 shared strings', () => {
  it('reads compressed and UTF-16 strings', () => {
    expect(readStrings(sstRecords(['alpha', 'βeta', '日本', '']), 4)).toEqual([
      'alpha',
      'βeta',
      '日本',
      '',
    ]);
  });

  it('switches from compressed to UTF-16 in the middle of a string', () => {
    const sst = sharedStrings(1, [
      [...u16(5), 0, ...characters('abc', false)],
      [1, ...characters('日本', true)],
    ]);
    expect(readStrings(sst, 1)).toEqual(['abc日本']);
  });

  it('switches from UTF-16 to compressed in the middle of a string', () => {
    const sst = sharedStrings(1, [
      [...u16(5), 1, ...characters('日本', true)],
      [0, ...characters('xyz', false)],
    ]);
    expect(readStrings(sst, 1)).toEqual(['日本xyz']);
  });

  it('reads the flags again when the characters start in a CONTINUE record', () => {
    const sst = sharedStrings(2, [
      [...u16(3), 0],
      [1, ...characters('ñü✓', true), ...u16(2), 0, ...characters('ok', false)],
    ]);
    expect(readStrings(sst, 2)).toEqual(['ñü✓', 'ok']);
  });

  it('reads a CONTINUE record that starts with a new string without a flags byte', () => {
    const sst = sharedStrings(2, [
      [...u16(3), 0, ...characters('one', false)],
      [...u16(3), 1, ...characters('two', true)],
    ]);
    expect(readStrings(sst, 2)).toEqual(['one', 'two']);
  });

  it('skips rich text runs and phonetic blocks split across CONTINUE records', () => {
    const runs = new Array(8).fill(9);
    const phonetic = new Array(10).fill(4);
    const sst = sharedStrings(3, [
      [...u16(4), 0x08, ...u16(2), ...characters('bold', false), ...runs.slice(0, 3)],
      [
        ...runs.slice(3),
        ...u16(4),
        0x04,
        ...u32(10),
        ...characters('kana', false),
        ...phonetic.slice(0, 4),
      ],
      [...phonetic.slice(4), ...u16(4), 0x0d, ...u16(2), ...u32(10), ...characters('日本', true)],
      [0, ...characters('ab', false), ...runs, ...phonetic],
    ]);
    expect(readStrings(sst, 3)).toEqual(['bold', 'kana', '日本ab']);
  });

  it('crosses empty CONTINUE records', () => {
    const sst = sharedStrings(1, [
      [...u16(4), 0, ...characters('ab', false)],
      [],
      [0, ...characters('cd', false)],
    ]);
    expect(readStrings(sst, 1)).toEqual(['abcd']);
  });

  it('reads a string longer than one record', () => {
    const text = 'ж'.repeat(9000);
    const wide = characters(text, true);
    const sst = sharedStrings(1, [
      [...u16(text.length), 1, ...wide.slice(0, 8200)],
      [1, ...wide.slice(8200, 16400)],
      [1, ...wide.slice(16400)],
    ]);
    expect(readStrings(sst, 1)).toEqual([text]);
  });

  it('stops at the end of the data when the unique count is too high', () => {
    const sst = sharedStrings(5, [[...u16(2), 0, ...characters('hi', false)]]);
    expect(readStrings(sst, 2)).toEqual(['hi', '']);
  });

  it.each([
    [
      'a string that runs past the records',
      [[...u16(10), 0, ...characters('abcd', false)]],
      /runs past the end of its record/,
    ],
    [
      'a string cut inside a UTF-16 character',
      [
        [...u16(2), 1, ...characters('日', true), 0x2c],
        [1, 0x67, 0x2c],
      ],
      /cut in the middle of a character/,
    ],
  ])('rejects %s', (_, segments, message) => {
    const error = failureOf(() => readStrings(sharedStrings(1, segments), 1));
    expect(error.code).toBe('INVALID_FILE');
    expect(error.message).toMatch(message);
  });
});

describe('BIFF8 sheet layout', () => {
  it('reads row heights, hidden rows and row outline levels', () => {
    const sheet = readSheet([
      rowRecord(0, { heightTwips: 600, flags: 0x40 }),
      rowRecord(1, { heightTwips: 600 }),
      rowRecord(2, { flags: 0x20 }),
      rowRecord(3, { flags: 0x02 }),
      rowRecord(4, { heightTwips: 0, flags: 0x40 }),
      rowRecord(5, { heightTwips: 0x8000 | 400, flags: 0x40 | 0x20 | 0x01 }),
      numberRecord(0, 0, 1),
    ]);
    expect(sheet.rowHeights).toEqual({ 0: 30, 5: 20 });
    expect(sheet.hiddenRows).toEqual([2, 5]);
    expect(sheet.rowOutlineLevels).toEqual({ 3: 2, 5: 1 });
  });

  it('reads column widths, hidden columns and column outline levels', () => {
    const sheet = readSheet([
      colInfoRecord(0, 1, 14 * 256),
      colInfoRecord(2, 2, 10 * 256, 0x01),
      colInfoRecord(3, 3, 12 * 256, 0x0200),
      colInfoRecord(4, 4, 8 * 256, 0x0202),
      colInfoRecord(5, 5, 0xffff),
      colInfoRecord(254, 300, 5 * 256),
    ]);
    expect(sheet.columnWidths?.slice(0, 6)).toEqual([14, 14, 10, undefined, 8, undefined]);
    expect(sheet.columnWidths?.length).toBe(256);
    expect(sheet.columnWidths?.[255]).toBe(5);
    expect(sheet.hiddenColumns).toEqual([2]);
    expect(sheet.columnOutlineLevels).toEqual({ 3: 2, 4: 2 });
  });

  it('leaves out layout the sheet does not have', () => {
    const sheet = readSheet([numberRecord(0, 0, 1)]);
    expect(Object.keys(sheet).sort()).toEqual(['data', 'name', 'validations']);
  });

  it('reads merged ranges and skips invalid ones', () => {
    const sheet = readSheet([
      mergedCellsRecord([
        [0, 0, 0, 2],
        [3, 5, 1, 1],
        [4, 2, 0, 0],
        [0, 0, 300, 301],
      ]),
      record(RECORD.MERGEDCELLS, u16(9), u16(9), u16(9), u16(0), u16(1)),
    ]);
    expect(sheet.mergeCells).toEqual(['A1:C1', 'B4:B6', 'A10:B10']);
  });

  it.each([
    ['rows and columns', 0x0008, [2, 1], { row: 1, col: 2 }],
    ['rows only', 0x0108, [0, 3], { row: 3 }],
    ['a split pane', 0x0000, [2, 1], undefined],
    ['a frozen window without a pane', 0x0008, undefined, undefined],
    ['an empty frozen pane', 0x0008, [0, 0], undefined],
  ])('reads a freeze pane from %s', (_, flags, pane, expected) => {
    const records = [window2Record(flags), ...(pane ? [paneRecord(pane[0], pane[1])] : [])];
    expect(readSheet(records).freezePane).toEqual(expected);
  });
});

describe('parseXls input', () => {
  const bytes = buildXls({ sheets: [{ name: 'Sheet1', records: [numberRecord(0, 0, 1)] }] });

  it('takes an ArrayBuffer', () => {
    const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    expect(parseXls(buffer).sheets[0].data[0][0].value).toBe(1);
  });

  it('reads bytes that sit inside a larger buffer', () => {
    const larger = new Uint8Array(bytes.length + 10);
    larger.set(bytes, 7);
    expect(parseXls(larger.subarray(7, 7 + bytes.length)).sheets[0].data[0][0].value).toBe(1);
  });

  it('rejects input that is not bytes, and invalid limits', () => {
    const notBytes = failureOf(() => parseXls('file.xls' as unknown as Uint8Array));
    expect(notBytes.code).toBe('INVALID_INPUT');
    expect(notBytes.message).toMatch(/with the \.xls bytes/);
    expect(failureOf(() => parseXls(bytes, { maxCells: 0 })).code).toBe('INVALID_INPUT');
  });

  it('prefixes errors and keeps the cause', () => {
    const error = failureOf(() => parseXls(new Uint8Array(600)));
    expect(error.message).toMatch(/^Failed to parse \.xls file: /);
    expect(isExcelBridgeError(error.cause)).toBe(true);
  });

  it('reads a Blob with parseXlsFromFile, and rejects anything else', async () => {
    await expect(parseXlsFromFile(new Blob([bytes]))).resolves.toMatchObject({
      sheets: [{ name: 'Sheet1' }],
    });
    await expect(parseXlsFromFile(new Blob([bytes]), { maxCells: 0 })).rejects.toMatchObject({
      code: 'INVALID_INPUT',
    });
    await expect(parseXlsFromFile(null as unknown as Blob)).rejects.toMatchObject({
      code: 'INVALID_INPUT',
    });
  });
});

const odsWithMimetype = (
  mimetype: string,
  {
    sizes,
    extra = 0,
    method = 0,
    name = 'mimetype',
  }: { sizes?: number; extra?: number; method?: number; name?: string } = {}
): Uint8Array => {
  const data = new TextEncoder().encode(mimetype);
  const header = new Uint8Array(30 + name.length + extra);
  const view = new DataView(header.buffer);
  view.setUint32(0, 0x04034b50, true);
  view.setUint16(8, method, true);
  view.setUint32(18, sizes ?? data.length, true);
  view.setUint32(22, sizes ?? data.length, true);
  view.setUint16(26, name.length, true);
  view.setUint16(28, extra, true);
  header.set(new TextEncoder().encode(name), 30);
  return concat([header, data, Uint8Array.of(0x50, 0x4b, 0x03, 0x04)]);
};

describe('detectSpreadsheetFormat', () => {
  it.each([
    ['a ZIP file', createExcelFileBuffer([['a']]), 'xlsx'],
    ['an OpenDocument spreadsheet', createOdsBuffer([{ data: [['a']] }]), 'ods'],
    [
      'an ODS whose mimetype has a data descriptor',
      odsWithMimetype(ODS_CONTENT_TYPE, { sizes: 0 }),
      'ods',
    ],
    ['an ODS with an extra field', odsWithMimetype(ODS_CONTENT_TYPE, { extra: 4 }), 'ods'],
    ['an ODS template', odsWithMimetype(`${ODS_CONTENT_TYPE}-template`), 'xlsx'],
    ['a text document', odsWithMimetype('application/vnd.oasis.opendocument.text'), 'xlsx'],
    ['a compressed mimetype', odsWithMimetype(ODS_CONTENT_TYPE, { method: 8 }), 'xlsx'],
    [
      'a ZIP whose first entry is not the mimetype',
      odsWithMimetype(ODS_CONTENT_TYPE, { name: 'mimetypX' }),
      'xlsx',
    ],
    ['a truncated ODS header', createOdsBuffer([{ data: [] }]).subarray(0, 40), 'xlsx'],
    ['a compound file', buildXls(), 'xls'],
    ['text', new TextEncoder().encode('a,b\n1,2'), 'unknown'],
    ['an empty file', new Uint8Array(0), 'unknown'],
    ['a truncated signature', new Uint8Array([0xd0, 0xcf, 0x11]), 'unknown'],
  ])('says %s is %s', (_, bytes, format) => {
    expect(detectSpreadsheetFormat(bytes)).toBe(format);
    expect(detectSpreadsheetFormat(bytes.slice().buffer)).toBe(format);
  });

  it('rejects input that is not bytes', () => {
    expect(() => detectSpreadsheetFormat({} as Uint8Array)).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
  });
});
