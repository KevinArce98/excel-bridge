import { afterEach, describe, expect, it, vi } from 'vitest';
import { strFromU8 } from 'fflate';
import {
  chart,
  threadedComment,
  ExcelBridgeError,
  ExcelWriter,
  createXlsb,
  createXlsbBuffer,
  dateToExcelSerial,
  isExcelBridgeError,
  note,
  parseExcel,
  parseXlsb,
  sheetView,
} from '../src';
import type { CellStyle, ExcelData, ParsedWorkbook } from '../src';
import { BRT, decodeRecords, partsOf, readWide, view } from './helpers/xlsb';
import type { DecodedRecord } from './helpers/xlsb';

const failureOf = (run: () => unknown): ExcelBridgeError => {
  try {
    run();
  } catch (error) {
    if (isExcelBridgeError(error)) return error;
    throw error;
  }
  throw new Error('expected an ExcelBridgeError');
};

const recordsOf = (bytes: Uint8Array, path: string): DecodedRecord[] =>
  decodeRecords(partsOf(bytes)[path]);

const ofType = (records: DecodedRecord[], type: number) =>
  records.filter(record => record.type === type);

const SAMPLE: ExcelData[] = [
  {
    data: [
      ['Name', 'Amount', 'Day', 'Paid', 'Status'],
      ['Ana', 1250.5, new Date(2024, 0, 15), true, { error: '#N/A' }],
      ['Bo', -3, new Date(2024, 1, 29, 13, 45), false, { formula: 'B3*2', result: -6 }],
      [
        { text: '=not a formula' },
        { formula: 'NOW()', result: new Date(2025, 5, 1) },
        { formula: 'A1', result: 'cached' },
        { formula: 'B1>0', result: true },
        { formula: '1/0', result: { error: '#DIV/0!' } },
      ],
      [null, undefined, 1e15, 0.1, 2 ** 29],
      [
        {
          richText: [
            { text: 'rich ', bold: true },
            { text: 'text', color: '#FF0000' },
          ],
        },
      ],
    ],
    styles: {
      '0-0': { bold: true, background: '#DDEEFF', border: true },
      '1-1': { numberFormat: '#,##0.00', italic: true, color: '#C00000' },
      '1-2': { numberFormat: 'dd/mm/yyyy' },
      '2-2': { numberFormat: '0.00', bold: true },
      '4-0': { background: '#FFFF00' },
    },
    mergeCells: ['A7:C7', 'D7:E8'],
    options: {
      name: 'Report',
      columnWidths: [18, 12.5, undefined as unknown as number, 9],
      rowHeights: { 0: 28, 9: 40 },
      hiddenRows: [8],
      hiddenColumns: [5],
      freezePane: { row: 1, col: 1 },
    },
  },
  { data: [['second']], options: { name: 'Hidden', state: 'hidden' } },
  { data: [], options: { name: 'Empty' } },
  { data: [[1]], options: { name: 'Very hidden', state: 'veryHidden' } },
];

const comparable = (workbook: ParsedWorkbook) =>
  workbook.sheets.map(sheet => ({
    name: sheet.name,
    state: sheet.state,
    values: sheet.data.map(row =>
      row.map(({ type, value }) => ({
        type,
        value: type === 'date' ? (value as Date).toISOString() : value,
      }))
    ),
    numberFormats: Object.fromEntries(
      Object.entries(sheet.styles ?? {})
        .filter(([, style]) => style.numberFormat !== undefined)
        .map(([key, style]) => [key, style.numberFormat])
    ),
    mergeCells: sheet.mergeCells,
    freezePane: sheet.freezePane,
    columnWidths: sheet.columnWidths,
    hiddenColumns: sheet.hiddenColumns,
    rowHeights: sheet.rowHeights,
    hiddenRows: sheet.hiddenRows,
  }));

describe('createXlsbBuffer', () => {
  it('reads back like the same sheets written as .xlsx', () => {
    const xlsb = parseXlsb(createXlsbBuffer(SAMPLE));
    const xlsx = parseExcel(new ExcelWriter({ sharedStrings: true }).createWorkbookBuffer(SAMPLE));
    expect(comparable(xlsb)).toEqual(comparable(xlsx));
    expect(xlsb.sheets[0].data[4][2].value).toBe(1e15);
  });

  it('writes the package parts and content types Excel writes for .xlsb', () => {
    const parts = partsOf(
      createXlsbBuffer(SAMPLE, { creator: 'A & B', title: 'T<1>', subject: 'S' })
    );
    expect(Object.keys(parts).sort()).toEqual([
      '[Content_Types].xml',
      '_rels/.rels',
      'docProps/app.xml',
      'docProps/core.xml',
      'xl/_rels/workbook.bin.rels',
      'xl/sharedStrings.bin',
      'xl/styles.bin',
      'xl/workbook.bin',
      'xl/worksheets/sheet1.bin',
      'xl/worksheets/sheet2.bin',
      'xl/worksheets/sheet3.bin',
      'xl/worksheets/sheet4.bin',
    ]);
    const contentTypes = strFromU8(parts['[Content_Types].xml']);
    expect(contentTypes).toContain(
      '<Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>'
    );
    expect(contentTypes).toContain(
      '<Override PartName="/xl/worksheets/sheet4.bin" ContentType="application/vnd.ms-excel.worksheet"/>'
    );
    expect(contentTypes).toContain('ContentType="application/vnd.ms-excel.styles"');
    expect(contentTypes).toContain('ContentType="application/vnd.ms-excel.sharedStrings"');
    expect(strFromU8(parts['_rels/.rels'])).toContain('Target="xl/workbook.bin"');
    const relationships = strFromU8(parts['xl/_rels/workbook.bin.rels']);
    expect(relationships).toContain(
      'Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.bin"'
    );
    expect(relationships).toContain(
      'Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.bin"'
    );
    expect(relationships).toContain(
      'Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.bin"'
    );
    const core = strFromU8(parts['docProps/core.xml']);
    expect(core).toContain('<dc:creator>A &amp; B</dc:creator>');
    expect(core).toContain('<dc:title>T&lt;1&gt;</dc:title>');
    expect(core).toContain('<dc:subject>S</dc:subject>');
  });

  it('leaves the shared strings part out when no cell holds text', () => {
    const parts = partsOf(createXlsbBuffer([{ data: [[1, true]] }]));
    expect(parts['xl/sharedStrings.bin']).toBeUndefined();
    expect(strFromU8(parts['[Content_Types].xml'])).not.toContain('sharedStrings');
    expect(strFromU8(parts['docProps/core.xml'])).toContain(
      '<dc:creator>Excel Bridge</dc:creator>'
    );
  });

  it('writes the workbook records with the sheet states and the first visible sheet active', () => {
    const records = recordsOf(
      createXlsbBuffer([
        { data: [], options: { name: 'H', state: 'hidden' } },
        { data: [], options: { name: 'Shown' } },
        { data: [], options: { name: 'V', state: 'veryHidden' } },
      ]),
      'xl/workbook.bin'
    );
    expect(records.map(record => record.type)).toEqual([
      BRT.BEGIN_BOOK,
      0x80,
      BRT.WB_PROP,
      0x87,
      BRT.BOOK_VIEW,
      0x88,
      0x8f,
      BRT.BUNDLE_SH,
      BRT.BUNDLE_SH,
      BRT.BUNDLE_SH,
      0x90,
      BRT.END_BOOK,
    ]);
    const bookView = view(ofType(records, BRT.BOOK_VIEW)[0].payload);
    expect([bookView.getUint32(20, true), bookView.getUint32(24, true)]).toEqual([1, 1]);
    expect(
      ofType(records, BRT.BUNDLE_SH).map(({ payload }) => {
        const relationship = readWide(payload, 8);
        return [
          view(payload).getUint32(0, true),
          view(payload).getUint32(4, true),
          relationship,
          readWide(payload, 12 + relationship.length * 2),
        ];
      })
    ).toEqual([
      [1, 1, 'rId1', 'H'],
      [0, 2, 'rId2', 'Shown'],
      [2, 3, 'rId3', 'V'],
    ]);
  });

  it('writes the worksheet records in the order the format requires', () => {
    const records = recordsOf(createXlsbBuffer(SAMPLE), 'xl/worksheets/sheet1.bin');
    const types = records.map(record => record.type);
    const first = (type: number) => types.indexOf(type);
    expect(types[0]).toBe(BRT.BEGIN_SHEET);
    expect(types.at(-1)).toBe(BRT.END_SHEET);
    expect(first(BRT.WS_DIM)).toBeLessThan(first(0x85));
    expect(first(BRT.PANE)).toBeGreaterThan(first(BRT.BEGIN_WS_VIEW));
    expect(first(0x186)).toBeLessThan(first(BRT.BEGIN_SHEET_DATA));
    expect(first(BRT.BEGIN_MERGE_CELLS)).toBeGreaterThan(first(BRT.END_SHEET_DATA));
    const dimension = view(ofType(records, BRT.WS_DIM)[0].payload);
    expect([0, 4, 8, 12].map(at => dimension.getUint32(at, true))).toEqual([0, 5, 0, 4]);
    const sheetView = view(ofType(records, BRT.BEGIN_WS_VIEW)[0].payload);
    expect(sheetView.getUint16(0, true)).toBe(0x039c | 0x0040);
    expect(sheetView.getUint8(14)).toBe(64);
    expect(sheetView.getUint16(18, true)).toBe(100);
    const pane = view(ofType(records, BRT.PANE)[0].payload);
    expect([pane.getFloat64(0, true), pane.getFloat64(8, true)]).toEqual([1, 1]);
    expect([pane.getUint32(16, true), pane.getUint32(20, true), pane.getUint32(24, true)]).toEqual([
      1, 1, 0,
    ]);
    expect(pane.getUint8(28)).toBe(3);
    expect(
      ofType(records, BRT.COL_INFO).map(({ payload }) =>
        [0, 4, 8, 12]
          .map(at => view(payload).getUint32(at, true))
          .concat(view(payload).getUint16(16, true))
      )
    ).toEqual([
      [0, 0, 18 * 256, 0, 2],
      [1, 1, 3200, 0, 2],
      [3, 3, 9 * 256, 0, 2],
      [5, 5, 2340, 0, 3],
    ]);
    const rows = ofType(records, BRT.ROW_HEADER).map(({ payload }) => [
      view(payload).getUint32(0, true),
      view(payload).getUint16(8, true),
      payload[11],
    ]);
    expect(rows).toEqual([
      [0, 560, 0x20],
      [1, 300, 0],
      [2, 300, 0],
      [3, 300, 0],
      [4, 300, 0],
      [5, 300, 0],
      [8, 300, 0x10],
      [9, 800, 0x20],
    ]);
  });

  it('marks only the active sheet as selected and writes no pane without frozen cells', () => {
    const bytes = createXlsbBuffer([{ data: [[1]] }, { data: [[2]], options: { freezePane: {} } }]);
    const flags = (path: string) =>
      view(ofType(recordsOf(bytes, path), BRT.BEGIN_WS_VIEW)[0].payload).getUint16(0, true);
    expect(flags('xl/worksheets/sheet1.bin') & 0x40).toBe(0x40);
    expect(flags('xl/worksheets/sheet2.bin') & 0x40).toBe(0);
    expect(ofType(recordsOf(bytes, 'xl/worksheets/sheet2.bin'), BRT.PANE)).toEqual([]);
  });

  it.each([
    [{ row: 2 }, 2, 0, 2],
    [{ col: 3 }, 0, 3, 1],
  ])('marks the active pane of %j', (freezePane, rows, columns, active) => {
    const records = recordsOf(
      createXlsbBuffer([{ data: [[1]], options: { freezePane } }]),
      'xl/worksheets/sheet1.bin'
    );
    const pane = view(ofType(records, BRT.PANE)[0].payload);
    expect([pane.getFloat64(0, true), pane.getFloat64(8, true), pane.getUint32(24, true)]).toEqual([
      columns,
      rows,
      active,
    ]);
    expect(
      parseXlsb(createXlsbBuffer([{ data: [[1]], options: { freezePane } }])).sheets[0].freezePane
    ).toEqual(freezePane);
  });

  it('writes integers as RK numbers, other numbers as doubles and column spans per 1024 columns', () => {
    const row: number[] = [];
    row[0] = 1;
    row[5] = -(2 ** 29);
    row[1023] = 2 ** 29 - 1;
    row[1024] = 0.5;
    row[3000] = -0;
    row[16383] = 2 ** 29;
    const bytes = createXlsbBuffer([{ data: [row] }]);
    const records = recordsOf(bytes, 'xl/worksheets/sheet1.bin');
    expect(
      records
        .filter(record => record.type === BRT.CELL_RK || record.type === BRT.CELL_REAL)
        .map(record => [record.type, view(record.payload).getUint32(0, true)])
    ).toEqual([
      [BRT.CELL_RK, 0],
      [BRT.CELL_RK, 5],
      [BRT.CELL_RK, 1023],
      [BRT.CELL_REAL, 1024],
      [BRT.CELL_REAL, 3000],
      [BRT.CELL_REAL, 16383],
    ]);
    const header = view(ofType(records, BRT.ROW_HEADER)[0].payload);
    expect(header.getUint32(13, true)).toBe(4);
    expect(Array.from({ length: 8 }, (_, index) => header.getUint32(17 + index * 4, true))).toEqual(
      [0, 1023, 1024, 1024, 3000, 3000, 16383, 16383]
    );
    const values = parseXlsb(bytes).sheets[0].data[0];
    expect([values[5].value, values[1023].value, values[3000].value, values[16383].value]).toEqual([
      -(2 ** 29),
      2 ** 29 - 1,
      -0,
      2 ** 29,
    ]);
  });

  it('writes an empty sheet with the A1 dimension', () => {
    const records = recordsOf(createXlsbBuffer([{ data: [] }]), 'xl/worksheets/sheet1.bin');
    const dimension = view(ofType(records, BRT.WS_DIM)[0].payload);
    expect([0, 4, 8, 12].map(at => dimension.getUint32(at, true))).toEqual([0, 0, 0, 0]);
    expect(ofType(records, BRT.ROW_HEADER)).toEqual([]);
  });

  it('writes blank cells only when they carry a style', () => {
    const bytes = createXlsbBuffer([
      {
        data: [[null, undefined, { formula: 'A1' }, null]],
        styles: { '0-3': { background: '#00FF00' }, '0-2': { bold: true } },
      },
    ]);
    const blanks = ofType(recordsOf(bytes, 'xl/worksheets/sheet1.bin'), BRT.CELL_BLANK);
    expect(blanks.map(({ payload }) => view(payload).getUint32(0, true))).toEqual([2, 3]);
  });

  it('shares repeated strings and counts every use', () => {
    const records = recordsOf(
      createXlsbBuffer([{ data: [['a', 'b', 'a']] }, { data: [['a', 'ж😀']] }]),
      'xl/sharedStrings.bin'
    );
    const header = view(records[0].payload);
    expect([header.getUint32(0, true), header.getUint32(4, true)]).toEqual([5, 3]);
    expect(ofType(records, BRT.SST_ITEM).map(({ payload }) => readWide(payload, 1))).toEqual([
      'a',
      'b',
      'ж😀',
    ]);
  });

  it('writes large sheets and long strings that outgrow the first buffer', () => {
    const long = 'é'.repeat(32767);
    const data = Array.from({ length: 5000 }, (_, row) => [row, `row ${row}`, row / 7]);
    data[2500].push(long);
    const sheet = parseXlsb(createXlsbBuffer([{ data }])).sheets[0];
    expect(sheet.data).toHaveLength(5000);
    expect(sheet.data[4999].map(cell => cell.value)).toEqual([4999, 'row 4999', 4999 / 7]);
    expect(sheet.data[2500][3].value).toBe(long);
  });

  it('writes one column record for a run of equal columns', () => {
    const records = recordsOf(
      createXlsbBuffer([
        { data: [[1]], options: { columnWidths: [10, 10, 10, 11], hiddenColumns: [4, 5] } },
      ]),
      'xl/worksheets/sheet1.bin'
    );
    expect(
      ofType(records, BRT.COL_INFO).map(({ payload }) => [
        view(payload).getUint32(0, true),
        view(payload).getUint32(4, true),
      ])
    ).toEqual([
      [0, 2],
      [3, 3],
      [4, 5],
    ]);
  });

  it('computes column widths with autoWidth and accepts the options it ignores', () => {
    const sheet = parseXlsb(
      createXlsbBuffer([
        {
          data: [['a fairly long heading', 1]],
          validations: [],
          options: { autoWidth: true, rowOutlineLevels: {} },
        },
      ])
    ).sheets[0];
    expect(sheet.columnWidths).toEqual([28, 8]);
  });
});

describe('createXlsbBuffer styles', () => {
  const styleRecords = (data: ExcelData) => recordsOf(createXlsbBuffer([data]), 'xl/styles.bin');

  const fontsOf = (records: DecodedRecord[]) =>
    ofType(records, BRT.FONT).map(({ payload }) => {
      const font = view(payload);
      return {
        twips: font.getUint16(0, true),
        flags: font.getUint16(2, true),
        weight: font.getUint16(4, true),
        underline: payload[8],
        charset: payload[10],
        color: [...payload.subarray(12, 20)],
        scheme: payload[20],
        name: readWide(payload, 21),
      };
    });

  const xfsOf = (records: DecodedRecord[]) => {
    const begin = records.findIndex(record => record.type === 0x269);
    const end = records.findIndex(record => record.type === 0x26a);
    return records.slice(begin + 1, end).map(({ payload }) => {
      const xf = view(payload);
      return {
        parent: xf.getUint16(0, true),
        format: xf.getUint16(2, true),
        font: xf.getUint16(4, true),
        fill: xf.getUint16(6, true),
        border: xf.getUint16(8, true),
        rotation: payload[10],
        indent: payload[11],
        alignment: xf.getUint16(12, true),
        applied: xf.getUint16(14, true),
      };
    });
  };

  it('writes the default style sheet records', () => {
    const records = styleRecords({ data: [[1]] });
    expect(records.map(record => record.type)).toEqual([
      0x116,
      0x263,
      BRT.FONT,
      0x264,
      0x25b,
      BRT.FILL,
      BRT.FILL,
      0x25c,
      0x265,
      BRT.BORDER,
      0x266,
      0x272,
      BRT.XF,
      0x273,
      0x269,
      BRT.XF,
      0x26a,
      0x26b,
      BRT.STYLE,
      0x26c,
      0x1f9,
      0x1fa,
      0x1fc,
      0x1fd,
      0x117,
    ]);
    expect(fontsOf(records)).toEqual([
      {
        twips: 220,
        flags: 0,
        weight: 400,
        underline: 0,
        charset: 1,
        color: [0, 0, 0, 0, 0, 0, 0, 0],
        scheme: 0,
        name: 'Calibri',
      },
    ]);
    const fills = ofType(records, BRT.FILL).map(({ payload }) => [
      payload.length,
      view(payload).getUint32(0, true),
    ]);
    expect(fills).toEqual([
      [68, 0],
      [68, 0x11],
    ]);
    const [styleXf] = ofType(records, BRT.XF);
    expect(view(styleXf.payload).getUint16(0, true)).toBe(0xffff);
    expect(xfsOf(records)).toEqual([
      {
        parent: 0,
        format: 0,
        font: 0,
        fill: 0,
        border: 0,
        rotation: 0,
        indent: 0,
        alignment: 0x1010,
        applied: 0,
      },
    ]);
    const style = ofType(records, BRT.STYLE)[0].payload;
    expect([
      view(style).getUint32(0, true),
      view(style).getUint16(4, true),
      style[6],
      style[7],
    ]).toEqual([0, 1, 0, 0xff]);
    expect(readWide(style, 8)).toBe('Normal');
    const tableStyles = ofType(records, 0x1fc)[0].payload;
    expect(readWide(tableStyles, 4)).toBe('TableStyleMedium2');
  });

  it('encodes fonts, fills, borders, alignment, protection and number formats', () => {
    const records = styleRecords({
      data: [[1, 2, 3, new Date(2024, 0, 1), new Date(2024, 0, 2)]],
      styles: {
        '0-0': {
          bold: true,
          italic: true,
          underline: true,
          strike: true,
          color: '#123',
          fontSize: 14.5,
          fontName: 'Arial',
          background: '#80FF0000',
          align: 'right',
          verticalAlign: 'middle',
          wrapText: true,
          shrinkToFit: true,
          textRotation: -45,
          indent: 3,
          locked: false,
          hidden: true,
          numberFormat: '0.0%',
        },
        '0-1': {
          border: {
            top: 'thick',
            bottom: { style: 'double', color: '#00FF00' },
            left: 'slantDashDot',
            diagonal: 'hair',
            diagonalUp: true,
            diagonalDown: true,
          },
          verticalAlign: 'top',
          align: 'left',
          textRotation: 255,
        },
        '0-2': {
          border: { style: 'dashed', color: '#0000FF' },
          align: 'center',
          verticalAlign: 'bottom',
        },
        '0-3': { numberFormat: 'yyyy-mm-dd' },
        '0-4': { numberFormat: '0.00', bold: true },
      },
    });

    const fonts = fontsOf(records);
    expect(fonts[1]).toEqual({
      twips: 290,
      flags: 0x02 | 0x08,
      weight: 700,
      underline: 1,
      charset: 1,
      color: [0x05, 0, 0, 0, 0x11, 0x22, 0x33, 0xff],
      scheme: 0,
      name: 'Arial',
    });
    const fill = ofType(records, BRT.FILL)[2].payload;
    expect(view(fill).getUint32(0, true)).toBe(1);
    expect([...fill.subarray(4, 20)]).toEqual([
      0x05, 0, 0, 0, 0xff, 0, 0, 0xff, 0, 0, 0, 0, 0, 0, 0, 0,
    ]);
    expect([...fill.subarray(20)].every(byte => byte === 0)).toBe(true);

    const borders = ofType(records, BRT.BORDER).map(({ payload }) => payload);
    const lines = (border: Uint8Array) =>
      [0, 1, 2, 3, 4].map(index => [
        border[1 + index * 10],
        [...border.subarray(3 + index * 10, 11 + index * 10)],
      ]);
    expect(borders[0]).toEqual(new Uint8Array(51));
    expect(borders[1][0]).toBe(3);
    expect(lines(borders[1])).toEqual([
      [5, [5, 0, 0, 0, 0, 0, 0, 0xff]],
      [6, [5, 0, 0, 0, 0, 0xff, 0, 0xff]],
      [13, [5, 0, 0, 0, 0, 0, 0, 0xff]],
      [0, [0, 0, 0, 0, 0, 0, 0, 0]],
      [7, [5, 0, 0, 0, 0, 0, 0, 0xff]],
    ]);
    expect(lines(borders[2]).map(([style]) => style)).toEqual([3, 3, 3, 3, 0]);
    expect([...borders[2].subarray(3, 11)]).toEqual([5, 0, 0, 0, 0, 0, 0xff, 0xff]);

    const formats = ofType(records, BRT.FMT).map(({ payload }) => [
      view(payload).getUint16(0, true),
      readWide(payload, 2),
    ]);
    expect(formats).toEqual([
      [164, '0.0%'],
      [165, 'yyyy-mm-dd'],
    ]);

    expect(xfsOf(records).slice(1)).toEqual([
      {
        parent: 0,
        format: 164,
        font: 1,
        fill: 2,
        border: 0,
        rotation: 135,
        indent: 3,
        alignment: 3 | (1 << 3) | 0x40 | 0x100 | 0x2000,
        applied: 0x01 | 0x02 | 0x04 | 0x10 | 0x20,
      },
      {
        parent: 0,
        format: 0,
        font: 0,
        fill: 0,
        border: 1,
        rotation: 255,
        indent: 0,
        alignment: 1 | 0x1000,
        applied: 0x04 | 0x08,
      },
      {
        parent: 0,
        format: 0,
        font: 0,
        fill: 0,
        border: 2,
        rotation: 0,
        indent: 0,
        alignment: 2 | (2 << 3) | 0x1000,
        applied: 0x04 | 0x08,
      },
      {
        parent: 0,
        format: 165,
        font: 0,
        fill: 0,
        border: 0,
        rotation: 0,
        indent: 0,
        alignment: 0x1010,
        applied: 0x01,
      },
      {
        parent: 0,
        format: 14,
        font: 2,
        fill: 0,
        border: 0,
        rotation: 0,
        indent: 0,
        alignment: 0x1010,
        applied: 0x01 | 0x02,
      },
    ]);
  });

  it('reuses one XF for equal styles and one date XF for unstyled dates', () => {
    const shared = { bold: true };
    const records = styleRecords({
      data: [[1, 2, new Date(2024, 0, 1), new Date(2024, 0, 2)]],
      styles: { '0-0': shared, '0-1': { bold: true } },
    });
    expect(xfsOf(records).map(xf => [xf.font, xf.format])).toEqual([
      [0, 0],
      [1, 0],
      [0, 14],
    ]);
  });

  it('treats an empty number format as none', () => {
    const records = styleRecords({ data: [[1]], styles: { '0-0': { numberFormat: '' } } });
    expect(ofType(records, BRT.FMT)).toEqual([]);
  });

  const manyStyles = (count: number, style: (index: number) => CellStyle): ExcelData => {
    const columns = 10_000;
    const data = Array.from({ length: Math.ceil(count / columns) }, (_, row) =>
      Array.from({ length: Math.min(columns, count - row * columns) }, () => 1)
    );
    const styles: Record<string, CellStyle> = {};
    for (let index = 0; index < count; index++) {
      styles[`${Math.floor(index / columns)}-${index % columns}`] = style(index);
    }
    return { data, styles };
  };

  it('stops at the number of cell styles the format holds', () => {
    const background = (index: number) => ({
      background: `#${index.toString(16).padStart(6, '0')}`,
    });
    expect(() => createXlsbBuffer([manyStyles(65_429, background)])).not.toThrow();
    const error = failureOf(() => createXlsbBuffer([manyStyles(65_430, background)]));
    expect(error.code).toBe('INVALID_INPUT');
    expect(error.message).toContain('at most 65430 cell styles');
  });

  it('stops at the number of number formats the format holds', () => {
    const error = failureOf(() =>
      createXlsbBuffer([manyStyles(65_373, index => ({ numberFormat: `0;"${index}"` }))])
    );
    expect(error.message).toContain('at most 65372 number formats');
  });

  it('writes the cell style id after the column', () => {
    const records = recordsOf(
      createXlsbBuffer([{ data: [[1]], styles: { '0-0': { bold: true } } }]),
      'xl/worksheets/sheet1.bin'
    );
    const [number] = ofType(records, BRT.CELL_RK);
    expect([...number.payload.subarray(4, 8)]).toEqual([1, 0, 0, 0]);
  });
});

describe('createXlsbBuffer input checks', () => {
  it.each([
    ['no sheets', [] as ExcelData[]],
    ['a sheet name with a slash', [{ data: [], options: { name: 'a/b' } }]],
    [
      'the same sheet name twice',
      [
        { data: [], options: { name: 'A' } },
        { data: [], options: { name: 'a' } },
      ],
    ],
    ['only hidden sheets', [{ data: [], options: { state: 'hidden' } }]],
    ['data that is not an array', [{ data: 'x' as unknown as [] }]],
    ['a row beyond the grid', [{ data: Object.assign([], { 1048576: [1] }) }]],
    ['a column beyond the grid', [{ data: [Object.assign([], { 16384: 1 })] }]],
    ['an infinite number', [{ data: [[Infinity]] }]],
    ['NaN with a style', [{ data: [[NaN]], styles: { '0-0': { bold: true } } }]],
    ['an invalid Date', [{ data: [[new Date('x')]] }]],
    ['an unknown error value', [{ data: [[{ error: '#BAD!' as '#N/A' }]] }]],
    ['an empty formula', [{ data: [[{ formula: '' }]] }]],
    ['an object without text', [{ data: [[{ foo: 1 } as never]] }]],
    [
      'a formula with a rich text result',
      [{ data: [[{ formula: 'A1', result: { richText: [{ text: 'a' }] } } as never]] }],
    ],
    ['rich text without runs', [{ data: [[{ richText: [] }]] }]],
    ['a rich text run without text', [{ data: [[{ richText: [{ bold: true } as never] }]] }]],
    [
      'a rich text run with a bad colour',
      [{ data: [[{ richText: [{ text: 'a', color: 'red' }] }]] }],
    ],
    ['a rich text run with a bad size', [{ data: [[{ richText: [{ text: 'a', fontSize: 0 }] }]] }]],
    ['text longer than a cell holds', [{ data: [['x'.repeat(32768)]] }]],
    ['a bad colour', [{ data: [[1]], styles: { '0-0': { color: 'blue' } } }]],
    ['a bad background', [{ data: [[1]], styles: { '0-0': { background: '#12' } } }]],
    ['a bad border style', [{ data: [[1]], styles: { '0-0': { border: 'wavy' as never } } }]],
    [
      'a border line without a style',
      [{ data: [[1]], styles: { '0-0': { border: { left: { color: '#000' } as never } } } }],
    ],
    [
      'a diagonal without a direction',
      [{ data: [[1]], styles: { '0-0': { border: { diagonal: 'thin' } } } }],
    ],
    [
      'a direction without a diagonal',
      [{ data: [[1]], styles: { '0-0': { border: { diagonalUp: true } } } }],
    ],
    ['a bad rotation', [{ data: [[1]], styles: { '0-0': { textRotation: 91 } } }]],
    ['a bad indent', [{ data: [[1]], styles: { '0-0': { indent: 251 } } }]],
    ['a bad font size', [{ data: [[1]], styles: { '0-0': { fontSize: 410 } } }]],
    ['a long font name', [{ data: [[1]], styles: { '0-0': { fontName: 'F'.repeat(32) } } }]],
    [
      'a long number format',
      [{ data: [[1]], styles: { '0-0': { numberFormat: '0'.repeat(256) } } }],
    ],
    [
      'a bad horizontal alignment',
      [{ data: [[1]], styles: { '0-0': { align: 'justify' as never } } }],
    ],
    [
      'a bad vertical alignment',
      [{ data: [[1]], styles: { '0-0': { verticalAlign: 'center' as never } } }],
    ],
    ['a bad column width', [{ data: [[1]], options: { columnWidths: [256] } }]],
    ['a bad row height', [{ data: [[1]], options: { rowHeights: { 0: 500 } } }]],
    ['a bad hidden row', [{ data: [[1]], options: { hiddenRows: [-1] } }]],
    ['a bad hidden column', [{ data: [[1]], options: { hiddenColumns: [16384] } }]],
    ['overlapping merges', [{ data: [[1]], mergeCells: ['A1:B2', 'B2:C3'] }]],
    ['a bad merge range', [{ data: [[1]], mergeCells: ['A1:B2:C3'] }]],
    ['a bad frozen row', [{ data: [[1]], options: { freezePane: { row: 1.5 } } }]],
    ['a bad frozen column', [{ data: [[1]], options: { freezePane: { col: 16384 } } }]],
  ])('rejects %s with INVALID_INPUT', (_, sheets) => {
    expect(failureOf(() => createXlsbBuffer(sheets)).code).toBe('INVALID_INPUT');
  });

  it('rejects input that is not an array of sheets', () => {
    expect(failureOf(() => createXlsbBuffer({} as ExcelData[])).code).toBe('INVALID_INPUT');
  });

  it.each([
    ['validations', { validations: [{ range: 'A1', type: 'list', formula1: '"a,b"' }] }],
    [
      'conditionalFormats',
      { conditionalFormats: [{ type: 'colorScale', range: 'A1', colors: ['#000', '#fff'] }] },
    ],
    ['hyperlinks', { hyperlinks: [{ range: 'A1', url: 'https://example.com' }] }],
    ['notes', { notes: [note('A1', 'n')] }],
    [
      'charts',
      { charts: [chart('C1', { type: 'column', series: [{ values: 'Sheet1!$A$1:$A$1' }] })] },
    ],
    [
      'threadedComments',
      { threadedComments: [threadedComment('B1', { author: 'Ana', text: 'Hi' })] },
    ],
    ['autoFilter', { options: { autoFilter: { range: 'A1:B1' } } }],
    ['view', { options: { view: sheetView({ zoom: 120 }) } }],
    ['rowOutlineLevels', { options: { rowOutlineLevels: { 0: 1 } } }],
    ['columnOutlineLevels', { options: { columnOutlineLevels: { 0: 1 } } }],
  ])('rejects %s, which it does not write', (feature, extra) => {
    const error = failureOf(() =>
      createXlsbBuffer([{ data: [[1]], ...(extra as Partial<ExcelData>) }])
    );
    expect(error.code).toBe('INVALID_INPUT');
    expect(error.message).toContain(feature);
    expect(error.message).toContain('Write an .xlsx with ExcelWriter instead');
  });
});

describe('createXlsb', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('returns a Blob with the .xlsb MIME type', async () => {
    const blob = createXlsb([{ data: [['a']] }]);
    expect(blob.type).toBe('application/vnd.ms-excel.sheet.binary.macroenabled.12');
    const workbook = parseXlsb(new Uint8Array(await blob.arrayBuffer()));
    expect(workbook.sheets[0].data[0][0].value).toBe('a');
  });

  it('throws UNSUPPORTED without Blob', () => {
    vi.stubGlobal('Blob', undefined);
    expect(failureOf(() => createXlsb([{ data: [['a']] }])).code).toBe('UNSUPPORTED');
  });

  it('writes dates as serial numbers in the 1900 date system', () => {
    const date = new Date(2024, 6, 4, 18, 30);
    const records = recordsOf(createXlsbBuffer([{ data: [[date]] }]), 'xl/worksheets/sheet1.bin');
    const [real] = ofType(records, BRT.CELL_REAL);
    expect(view(real.payload).getFloat64(8, true)).toBe(dateToExcelSerial(date));
    expect([...real.payload.subarray(4, 7)]).toEqual([1, 0, 0]);
  });
});
