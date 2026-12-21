import { afterEach, describe, expect, it, vi } from 'vitest';
import { XMLValidator } from 'fast-xml-parser';
import {
  ODS_CONTENT_TYPE,
  createOds,
  createOdsBuffer,
  dataValidation,
  detectSpreadsheetFormat,
  hyperlink,
  image,
  note,
  parseOds,
  readNotes,
  table,
} from '../src';
import type { CellStyle, ExcelData, ParsedWorkbook } from '../src';
import { odsFiles, odsPart } from './helpers/ods';

const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1,
  0, 0, 0, 1, 8, 2, 0, 0, 0,
]);

const roundTrip = (sheets: ExcelData[]): ParsedWorkbook =>
  parseOds(createOdsBuffer(sheets), { notes: readNotes() });

const values = (workbook: ParsedWorkbook, sheet = 0) =>
  workbook.sheets[sheet].data.map(row => row.map(cell => cell.value));

const contentOf = (sheets: ExcelData[]) => odsPart(createOdsBuffer(sheets), 'content.xml');

const readUint16 = (bytes: Uint8Array, offset: number) => bytes[offset] | (bytes[offset + 1] << 8);

describe('createOdsBuffer package', () => {
  it('stores the mimetype first and uncompressed, as OpenDocument requires', () => {
    const bytes = createOdsBuffer([{ data: [['a']] }]);
    expect([...bytes.subarray(0, 4)]).toEqual([0x50, 0x4b, 0x03, 0x04]);
    expect(readUint16(bytes, 8)).toBe(0);
    expect(readUint16(bytes, 26)).toBe(8);
    expect(readUint16(bytes, 28)).toBe(0);
    expect(new TextDecoder().decode(bytes.subarray(30, 38))).toBe('mimetype');
    expect(new TextDecoder().decode(bytes.subarray(38, 38 + ODS_CONTENT_TYPE.length))).toBe(
      ODS_CONTENT_TYPE
    );
    expect(ODS_CONTENT_TYPE).toBe('application/vnd.oasis.opendocument.spreadsheet');
    expect(detectSpreadsheetFormat(bytes)).toBe('ods');
  });

  it('writes a manifest that lists every part and well-formed XML', () => {
    const files = odsFiles(
      createOdsBuffer(
        [
          {
            data: [['<&>"\'', 1, true, new Date(2024, 0, 1)]],
            styles: { '0-0': { bold: true, fontName: 'Times New Roman', numberFormat: '0.00' } },
            options: { name: 'A & B', freezePane: { row: 1 } },
          },
        ],
        { creator: 'Ann & Bob', title: '<Report>', subject: 'Q1' }
      )
    );
    expect(Object.keys(files)).toEqual([
      'mimetype',
      'META-INF/manifest.xml',
      'content.xml',
      'styles.xml',
      'meta.xml',
      'settings.xml',
    ]);
    for (const path of ['content.xml', 'styles.xml', 'meta.xml', 'settings.xml']) {
      expect(files['META-INF/manifest.xml']).toContain(`manifest:full-path="${path}"`);
    }
    for (const [path, xml] of Object.entries(files)) {
      if (path !== 'mimetype') expect(XMLValidator.validate(xml), path).toBe(true);
    }
    expect(files['content.xml']).toContain(
      `<style:font-face style:name="Times New Roman" svg:font-family="'Times New Roman'"/>`
    );
    expect(files['meta.xml']).toContain('<dc:title>&lt;Report&gt;</dc:title>');
  });

  it('writes the document properties and reads them back', () => {
    const workbook = parseOds(
      createOdsBuffer([{ data: [[1]] }], { creator: 'Ann', title: 'Report', subject: 'Sales' })
    );
    expect(workbook.metadata).toMatchObject({ creator: 'Ann', title: 'Report', subject: 'Sales' });
    expect(workbook.metadata.created).toMatch(/^\d{4}-\d{2}-\d{2}T/);
    expect(parseOds(createOdsBuffer([{ data: [[1]] }])).metadata.creator).toBe('Excel Bridge');
    expect(parseOds(createOdsBuffer([{ data: [[1]] }], null as never)).metadata.creator).toBe(
      'Excel Bridge'
    );
  });
});

describe('createOdsBuffer parts that Excel needs', () => {
  it('gives every table style a master page that styles.xml defines', () => {
    const files = odsFiles(
      createOdsBuffer([
        { data: [[1]] },
        { data: [[2]], options: { name: 'Hidden', state: 'hidden' } },
      ])
    );
    const tableStyles =
      files['content.xml'].match(/<style:style [^>]*style:family="table"[^>]*>/g) ?? [];
    expect(tableStyles).toHaveLength(2);
    for (const style of tableStyles) expect(style).toContain('style:master-page-name="Default"');
    expect(files['styles.xml']).toContain(
      '<office:automatic-styles><style:page-layout style:name="pm1"/></office:automatic-styles><office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm1"/></office:master-styles>'
    );
  });

  it('turns off regular expressions in formulas', () => {
    expect(contentOf([{ data: [[1]] }])).toContain(
      '<office:spreadsheet><table:calculation-settings table:automatic-find-labels="false" table:use-regular-expressions="false" table:use-wildcards="true"/><table:table '
    );
  });

  it('writes a settings entry for every sheet, frozen or not', () => {
    const settings = odsPart(
      createOdsBuffer([
        { data: [[1]] },
        { data: [[2]], options: { name: 'Two', freezePane: { col: 1 } } },
      ]),
      'settings.xml'
    );
    expect(settings).not.toContain(
      '<config:config-item-map-named config:name="Tables"></config:config-item-map-named>'
    );
    expect(settings).toContain(
      '<config:config-item-map-entry config:name="Sheet1"><config:config-item config:name="HorizontalSplitMode" config:type="short">0</config:config-item>'
    );
    expect(settings).toContain(
      '<config:config-item-map-entry config:name="Two"><config:config-item config:name="HorizontalSplitMode" config:type="short">2</config:config-item>'
    );
  });

  it('writes times of day before 1900 as durations and reads them back', () => {
    const times = [
      new Date(1899, 11, 30, 2, 30),
      new Date(1899, 11, 31, 2, 0, 5, 250),
      new Date(1899, 11, 30),
      new Date(1900, 0, 1, 6),
      new Date(1899, 11, 29, 23),
    ];
    const sheets: ExcelData[] = [{ data: [times], styles: { '0-1': { numberFormat: 'h:mm' } } }];
    const content = contentOf(sheets);
    expect(content).toContain(
      'office:value-type="time" office:time-value="PT2H30M00S"><text:p>2:30</text:p>'
    );
    expect(content).toContain(
      'office:value-type="time" office:time-value="PT26H00M05.250S"><text:p>26:00</text:p>'
    );
    expect(content).toContain('office:value-type="time" office:time-value="PT0H00M00S"');
    expect(content).toContain('office:date-value="1900-01-01T06:00:00"');
    expect(content).toContain('office:date-value="1899-12-29T23:00:00"');
    const read = roundTrip(sheets).sheets[0];
    expect(read.data[0].map(cell => cell.value)).toEqual(times);
    expect(read.styles?.['0-0']).toEqual({ numberFormat: '[h]:mm:ss' });
    expect(read.styles?.['0-1']).toEqual({ numberFormat: 'h:mm' });
  });
});

describe('createOdsBuffer values', () => {
  it('round trips every kind of cell value', () => {
    const date = new Date(2024, 1, 29, 13, 45, 30, 250);
    const workbook = roundTrip([
      {
        data: [
          ['text', '', '  two  spaces ', 'tab\tand\nnew line', 'cr\r\nlf', '=not a formula'],
          [0, -1.5, 1e21, 123456789.123, true, false],
          [
            date,
            new Date(2024, 0, 1),
            { text: 'as text' },
            { error: '#DIV/0!' },
            { error: '#N/A' },
          ],
          [{ richText: [{ text: 'rich ', bold: true }, { text: 'text' }] }, null, undefined, 'end'],
        ],
      },
    ]);
    expect(values(workbook)).toEqual([
      ['text', '', '  two  spaces ', 'tab\tand\nnew line', 'cr\nlf', '=not a formula'],
      [0, -1.5, 1e21, 123456789.123, true, false],
      [date, new Date(2024, 0, 1), 'as text', '#DIV/0!', '#N/A'],
      ['rich text', null, null, 'end'],
    ]);
    expect(workbook.sheets[0].data[2].map(cell => [cell.type, cell.formula])).toEqual([
      ['date', undefined],
      ['date', undefined],
      ['string', undefined],
      ['error', undefined],
      ['error', undefined],
    ]);
  });

  it('writes formulas in OpenFormula syntax with their cached results', () => {
    const sheets: ExcelData[] = [
      {
        data: [
          [1, 2, { formula: 'SUM(A1:B1)', result: 3 }],
          [
            { formula: '=IF(A1>0,"yes","no")', result: 'yes' },
            { formula: 'A1>B1', result: false },
            { formula: 'DATE(2024,1,2)', result: new Date(2024, 0, 2) },
            { formula: '1/0', result: { error: '#DIV/0!' } },
            { formula: "'Other sheet'!A1+Data!B2" },
          ],
        ],
        options: { name: 'Data' },
      },
      { data: [[5]], options: { name: 'Other sheet' } },
    ];
    const content = contentOf(sheets);
    expect(content).toContain('table:formula="of:=SUM([.A1:.B1])" office:value-type="float"');
    expect(content).toContain(
      'table:formula="of:=IF([.A1]&gt;0;&quot;yes&quot;;&quot;no&quot;)" office:value-type="string" office:string-value="yes"'
    );
    expect(content).toContain(`table:formula="of:=[$'Other sheet'.A1]+[$Data.B2]"/>`);
    const cells = roundTrip(sheets).sheets[0].data.flat();
    expect(cells.map(({ type, value, formula }) => ({ type, value, formula }))).toEqual([
      { type: 'number', value: 1, formula: undefined },
      { type: 'number', value: 2, formula: undefined },
      { type: 'number', value: 3, formula: 'SUM(A1:B1)' },
      { type: 'string', value: 'yes', formula: 'IF(A1>0,"yes","no")' },
      { type: 'boolean', value: false, formula: 'A1>B1' },
      { type: 'date', value: new Date(2024, 0, 2), formula: 'DATE(2024,1,2)' },
      { type: 'error', value: '#DIV/0!', formula: '1/0' },
      { type: 'empty', value: null, formula: "'Other sheet'!A1+Data!B2" },
    ]);
  });

  it('writes percentages with the percentage value type', () => {
    const content = contentOf([
      {
        data: [[0.5, 0.25]],
        styles: { '0-0': { numberFormat: '0%' }, '0-1': { numberFormat: '"%"0' } },
      },
    ]);
    expect(content).toContain('office:value-type="percentage" office:value="0.5"');
    expect(content).toContain('office:value-type="float" office:value="0.25"');
  });

  it('groups identical neighbouring cells and rows with repeat counts', () => {
    const content = contentOf([{ data: [[1, 1, 1, 2], [1, 1, 1, 2], [], [], [7]] }]);
    expect(content).toContain(
      '<table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="3" office:value-type="float" office:value="1">'
    );
    expect(content).toContain(
      '<table:table-row table:number-rows-repeated="2"><table:table-cell/></table:table-row>'
    );
    const workbook = roundTrip([{ data: [[1, 1, 1, 2], [1, 1, 1, 2], [], [], [7]] }]);
    expect(values(workbook)).toEqual([[1, 1, 1, 2], [1, 1, 1, 2], undefined, undefined, [7]]);
  });

  it('keeps sparse rows sparse', () => {
    const data: ExcelData['data'] = [];
    data[3] = ['four'];
    data[100] = [null, 'hundred'];
    const workbook = roundTrip([{ data }]);
    expect(Object.keys(workbook.sheets[0].data)).toEqual(['3', '100']);
    expect(workbook.sheets[0].data[100][1].coordinate).toBe('B101');
  });

  it('writes an empty sheet with one row and one column', () => {
    const content = contentOf([{ data: [] }]);
    expect(content).toContain(
      '<table:table table:name="Sheet1" table:style-name="ta1"><table:table-column/><table:table-row><table:table-cell/></table:table-row></table:table>'
    );
    expect(roundTrip([{ data: [] }]).sheets[0].data).toEqual([]);
  });
});

describe('createOdsBuffer styles', () => {
  const styles: Record<string, CellStyle> = {
    '0-0': {
      bold: true,
      italic: true,
      underline: true,
      strike: true,
      color: '#C00',
      background: '#FFFF00',
      fontSize: 14,
      fontName: 'Georgia',
      align: 'center',
      verticalAlign: 'middle',
      wrapText: true,
      border: true,
    },
    '0-1': {
      border: {
        left: 'thick',
        right: { style: 'double', color: '#0000FF' },
        top: 'dotted',
        bottom: 'mediumDashed',
        diagonal: 'thin',
        diagonalUp: true,
        diagonalDown: true,
      },
      textRotation: -30,
      shrinkToFit: true,
      align: 'right',
    },
    '0-2': { border: { style: 'dashed', color: '#80FF0000' }, textRotation: 255, align: 'left' },
    '0-3': { numberFormat: '#,##0.00', verticalAlign: 'top', textRotation: 90 },
  };

  it('round trips the basic cell styles', () => {
    const read = roundTrip([{ data: [['a', 'b', 'c', 1234.5]], styles }]).sheets[0].styles;
    expect(read?.['0-0']).toEqual({
      bold: true,
      italic: true,
      underline: true,
      strike: true,
      color: '#CC0000',
      background: '#FFFF00',
      fontSize: 14,
      fontName: 'Georgia',
      align: 'center',
      verticalAlign: 'middle',
      wrapText: true,
      border: true,
    });
    expect(read?.['0-1']).toEqual({
      border: {
        left: { style: 'thick' },
        right: { style: 'double', color: '#0000FF' },
        top: { style: 'dotted' },
        bottom: { style: 'mediumDashed' },
        diagonal: { style: 'thin' },
        diagonalUp: true,
        diagonalDown: true,
      },
      textRotation: -30,
      shrinkToFit: true,
      align: 'right',
    });
    expect(read?.['0-2']).toEqual({
      border: {
        left: { style: 'dashed', color: '#FF0000' },
        right: { style: 'dashed', color: '#FF0000' },
        top: { style: 'dashed', color: '#FF0000' },
        bottom: { style: 'dashed', color: '#FF0000' },
      },
      textRotation: 255,
      align: 'left',
    });
    expect(read?.['0-3']).toEqual({
      numberFormat: '#,##0.00',
      verticalAlign: 'top',
      textRotation: 90,
    });
  });

  it('maps border styles OpenDocument lacks to the nearest line', () => {
    const lines = [
      'hair',
      'thin',
      'medium',
      'thick',
      'dashDot',
      'mediumDashDotDot',
      'slantDashDot',
    ] as const;
    const read =
      roundTrip([
        {
          data: [lines.map(String)],
          styles: Object.fromEntries(
            lines.map((style, index) => [`0-${index}`, { border: { left: style } }])
          ),
        },
      ]).sheets[0].styles ?? {};
    expect(
      lines.map((_, index) => (read[`0-${index}`].border as { left: { style: string } }).left.style)
    ).toEqual(['thin', 'thin', 'medium', 'thick', 'dashed', 'mediumDashed', 'mediumDashed']);
  });

  it('shares one automatic style between cells with the same style', () => {
    const style = { bold: true };
    const content = contentOf([
      { data: [['a', 'b'], ['c']], styles: { '0-0': style, '0-1': { bold: true }, '1-0': style } },
    ]);
    expect(content.match(/style:family="table-cell"/g)).toHaveLength(1);
  });

  it('gives dates a date style and booleans a boolean style', () => {
    const content = contentOf([
      {
        data: [[new Date(2024, 0, 1), new Date(2024, 0, 2), true, new Date(2024, 0, 3)]],
        styles: {
          '0-1': { numberFormat: 'dd/mm/yyyy', bold: true },
          '0-3': { numberFormat: '0.00' },
        },
      },
    ]);
    expect(content).toContain(
      '<number:boolean-style style:name="N3"><number:boolean/></number:boolean-style>'
    );
    const read = parseOds(
      createOdsBuffer([
        {
          data: [[new Date(2024, 0, 1), new Date(2024, 0, 2), true, new Date(2024, 0, 3)]],
          styles: {
            '0-1': { numberFormat: 'dd/mm/yyyy', bold: true },
            '0-3': { numberFormat: '0.00' },
          },
        },
      ])
    ).sheets[0];
    expect(read.styles).toEqual({
      '0-0': { numberFormat: 'yyyy-mm-dd' },
      '0-1': { bold: true, numberFormat: 'dd/mm/yyyy' },
      '0-3': { numberFormat: 'yyyy-mm-dd' },
    });
    expect(read.data[0].map(cell => cell.type)).toEqual(['date', 'date', 'boolean', 'date']);
  });

  it.each([
    '0',
    '0.00',
    '#,##0',
    '#,##0.00',
    '0%',
    '0.00%',
    '0.00E+00',
    '"$"#,##0.00',
    '[Red]0.00',
    '#,##0,',
    '0.0#',
    '@',
    '"Code: "@',
    'yyyy-mm-dd',
    'dd/mm/yyyy hh:mm',
    'd mmm yyyy',
    'dddd, mmmm d, yyyy',
    'h:mm AM/PM',
    'hh:mm:ss',
    'mm:ss.00',
    '[h]:mm:ss',
    '# ?/?',
    '# ??/16',
  ])('round trips the number format %s', format => {
    const value = /[ydhms]/.test(format.replace(/"[^"]*"|\[[^\]]*\]/g, ''))
      ? new Date(2024, 4, 6, 7, 8, 9)
      : 1234.5;
    const read = roundTrip([{ data: [[value]], styles: { '0-0': { numberFormat: format } } }]);
    expect(read.sheets[0].styles?.['0-0'].numberFormat).toBe(format);
  });

  it.each([
    ['#,##0.00;[Red](#,##0.00)', '#,##0.00'],
    ['[$€-407]#,##0.00', '"€"#,##0.00'],
    ['[$-409]yyyy', 'yyyy'],
    ['yy-m-d', 'yy-m-d'],
    ['yyy', 'yyyy'],
    ['mmmmm', 'mmmm'],
    ['#,##0.00 "kg"', '#,##0.00" kg"'],
    ['0.00_);(0.00)', '0.00 '],
    ['* #,##0', '#,##0'],
    ['\\X0', '"X"0'],
    ['"a""b"0', '"ab"0'],
    ['General', undefined],
    ['General" units"', 'General" units"'],
    ['[>100]0', undefined],
    ['0 0', undefined],
    ['0.0.0', undefined],
    ['abc0', undefined],
    ['"unterminated', undefined],
    ['[unterminated', undefined],
    ['0%@', undefined],
    ['yyyy@', undefined],
    ['General yyyy', undefined],
    ['"only text"', undefined],
  ])('writes the number format %s as %s', (format, expected) => {
    const read = roundTrip([{ data: [[5]], styles: { '0-0': { numberFormat: format } } }]);
    expect(read.sheets[0].styles?.['0-0']?.numberFormat).toBe(expected);
  });

  it.each([
    [{ color: 'red' }, 'Invalid colour "red"'],
    [{ background: '#12345' }, 'Invalid colour "#12345"'],
    [{ color: 5 as unknown as string }, 'Invalid colour "5"'],
    [{ border: 'wavy' as never }, 'Invalid border style "wavy"'],
    [
      { border: { left: { color: '#000000' } as never } },
      'Invalid border style "{"color":"#000000"}"',
    ],
    [{ border: { diagonal: 'thin' } }, 'A diagonal border needs both'],
    [{ border: { diagonalUp: true } }, 'A diagonal border needs both'],
    [{ textRotation: 91 }, 'Text rotation 91 must be a whole number from -90 to 90'],
    [{ textRotation: 1.5 }, 'Text rotation 1.5'],
    [{ fontSize: 500 }, 'Font size 500 must be a number from 1 to 409'],
    [{ fontSize: Number.NaN as number }, undefined],
    [{ align: 'justify' as never }, 'Alignment "justify" must be left, center or right'],
    [
      { verticalAlign: 'center' as never },
      'Vertical alignment "center" must be top, middle or bottom',
    ],
  ])('checks the style %j', (style, message) => {
    const write = () => createOdsBuffer([{ data: [['x']], styles: { '0-0': style as CellStyle } }]);
    if (message === undefined) expect(write).not.toThrow();
    else
      expect(write).toThrow(
        expect.objectContaining({
          code: 'INVALID_INPUT',
          message: expect.stringContaining(message),
        })
      );
  });

  it('ignores the style fields OpenDocument output does not carry', () => {
    const read = roundTrip([
      { data: [['x']], styles: { '0-0': { indent: 2, locked: false, hidden: true } } },
    ]);
    expect(read.sheets[0].styles).toBeUndefined();
  });
});

describe('createOdsBuffer layout', () => {
  it('round trips merges, widths, heights, hidden rows and columns and freeze panes', () => {
    const workbook = roundTrip([
      {
        data: [
          ['Merged', null, 'C1'],
          [null, null, 'C2'],
          ['a', 'covered value'],
        ],
        mergeCells: ['A1:B2', 'B3:D3', 'A10:B11'],
        options: {
          name: 'Layout',
          columnWidths: [20, undefined as unknown as number, 8.43, 0],
          rowHeights: { 0: 30, 5: 12.75 },
          hiddenRows: [1, 7],
          hiddenColumns: [3, 6],
          freezePane: { row: 2, col: 1 },
        },
      },
      { data: [['x']], options: { name: 'Rows', freezePane: { row: 3 } } },
      { data: [['x']], options: { name: 'Columns', freezePane: { col: 2 } } },
      { data: [['x']], options: { name: 'None', freezePane: { row: 0, col: 0 } } },
    ]);
    const [layout, rows, columns, none] = workbook.sheets;
    expect(layout.mergeCells).toEqual(['A1:B2', 'B3:D3', 'A10:B11']);
    expect(values(workbook)).toEqual([
      ['Merged', null, 'C1'],
      [null, null, 'C2'],
      ['a', 'covered value'],
    ]);
    expect(layout.columnWidths).toEqual([20, undefined, 8.43, 0]);
    expect(layout.hiddenColumns).toEqual([3]);
    expect(layout.rowHeights).toEqual({ 0: 30, 5: 12.75 });
    expect(layout.hiddenRows).toEqual([1, 7]);
    expect(layout.freezePane).toEqual({ row: 2, col: 1 });
    expect(rows.freezePane).toEqual({ row: 3 });
    expect(columns.freezePane).toEqual({ col: 2 });
    expect(none.freezePane).toBeUndefined();
  });

  it('writes layout past the last value, which the reader leaves out', () => {
    const content = contentOf([
      { data: [['x']], options: { rowHeights: { 4: 20 }, hiddenRows: [6], hiddenColumns: [5] } },
    ]);
    expect(content).toContain(
      '<table:table-row table:style-name="ro1"><table:table-cell/></table:table-row>'
    );
    expect(content).toContain(
      '<table:table-row table:visibility="collapse"><table:table-cell/></table:table-row>'
    );
    expect(content).toContain('<table:table-column table:visibility="collapse"/>');
  });

  it('measures column widths with autoWidth', () => {
    const read = roundTrip([
      { data: [['a much longer piece of text', 'b']], options: { autoWidth: true } },
    ]);
    expect(read.sheets[0].columnWidths).toEqual([35, 8]);
  });

  it('writes covered cells for a merge with no values', () => {
    const content = contentOf([{ data: [], mergeCells: ['B2:C3'] }]);
    expect(content).toContain(
      '<table:table-row><table:table-cell/><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2"/><table:covered-table-cell/></table:table-row><table:table-row><table:table-cell/><table:covered-table-cell table:number-columns-repeated="2"/></table:table-row>'
    );
  });

  it('keeps neighbouring merges with the same content apart', () => {
    const content = contentOf([{ data: [['a', 'a']], mergeCells: ['A1:A2', 'B1:B2'] }]);
    expect(content).not.toMatch(/number-columns-repeated="2"[^>]*spanned/);
    expect(
      roundTrip([{ data: [['a', 'a']], mergeCells: ['A1:A2', 'B1:B2'] }]).sheets[0].mergeCells
    ).toEqual(['A1:A2', 'B1:B2']);
  });

  it('marks hidden and very hidden sheets as not displayed and opens the first visible one', () => {
    const bytes = createOdsBuffer([
      { data: [[1]], options: { name: 'Secret', state: 'hidden' } },
      { data: [[2]], options: { name: 'Deep', state: 'veryHidden' } },
      { data: [[3]], options: { name: 'Shown' } },
    ]);
    expect(parseOds(bytes).sheets.map(sheet => sheet.state)).toEqual([
      'hidden',
      'hidden',
      undefined,
    ]);
    expect(odsPart(bytes, 'settings.xml')).toContain(
      '<config:config-item config:name="ActiveTable" config:type="string">Shown</config:config-item>'
    );
  });
});

describe('createOdsBuffer notes and unsupported features', () => {
  it('writes notes as annotations', () => {
    const workbook = roundTrip([
      {
        data: [['a'], ['b']],
        notes: [
          note('A1', 'First\nsecond line', { author: 'Ann', visible: true }),
          note('C5', 'On an empty cell', { width: 300 }),
        ],
      },
    ]);
    expect(workbook.sheets[0].notes).toEqual([
      { cell: 'A1', text: 'First\nsecond line', author: 'Ann', visible: true },
      { cell: 'C5', text: 'On an empty cell' },
    ]);
  });

  it('rejects notes that note() did not make and two notes on one cell', () => {
    expect(() => createOdsBuffer([{ data: [], notes: [{ cell: 'A1' } as never] }])).toThrow(
      'Create each entry of notes with note()'
    );
    expect(() =>
      createOdsBuffer([{ data: [], notes: [note('A1', 'x'), note('a1', 'y')] }])
    ).toThrow('Two notes on cell A1');
  });

  it('leaves out validations, conditional formats, hyperlinks, images, tables and sheet options it does not write', () => {
    const sheet: ExcelData = {
      data: [
        ['Name', 'Qty'],
        ['a', 1],
      ],
      validations: [dataValidation.list('B2', ['1', '2'])],
      conditionalFormats: [{ type: 'colorScale', range: 'B2', colors: ['#FF0000', '#00FF00'] }],
      hyperlinks: [hyperlink.url('A2', 'https://example.com')],
      images: [image(PNG, 'D1:E2')],
      tables: [table('A1:B2', { name: 'Sales' })],
      options: { autoFilter: { range: 'A1:B2' }, rowOutlineLevels: { 1: 1 } },
    };
    const files = odsFiles(createOdsBuffer([sheet]));
    expect(Object.keys(files)).toHaveLength(6);
    expect(files['content.xml']).not.toMatch(/validation|conditional|xlink|draw:|database-range/);
    expect(values(roundTrip([sheet]))).toEqual([
      ['Name', 'Qty'],
      ['a', 1],
    ]);
  });
});

describe('createOdsBuffer input checks', () => {
  it.each([
    [() => createOdsBuffer('nope' as never), 'Expected an array of sheets'],
    [() => createOdsBuffer([]), 'A workbook needs at least one sheet'],
    [() => createOdsBuffer([{} as ExcelData]), 'Sheet "Sheet1" needs a data array'],
    [() => createOdsBuffer([{ data: [], options: { name: 'a/b' } }]), 'Invalid sheet name "a/b"'],
    [
      () => createOdsBuffer([{ data: [] }, { data: [], options: { name: 'SHEET1' } }]),
      'is used twice',
    ],
    [
      () => createOdsBuffer([{ data: [], options: { state: 'hidden' } }]),
      'At least one sheet must be visible',
    ],
    [() => createOdsBuffer([{ data: [[{ formula: '' }]] }]), 'Cell A1 needs a formula'],
    [() => createOdsBuffer([{ data: [[new Date(Number.NaN)]] }]), 'Cell A1 holds an invalid Date'],
    [() => createOdsBuffer([{ data: [[new Date(-70000, 0, 1)]] }]), 'outside the years 0 to 9999'],
    [() => createOdsBuffer([{ data: [[Number.POSITIVE_INFINITY]] }]), 'Cell A1 holds Infinity'],
    [() => createOdsBuffer([{ data: [[{ error: '#BAD' as never }]] }]), 'Cell A1 holds #BAD'],
    [
      () => createOdsBuffer([{ data: [[{ richText: [] }]] }]),
      'Cell A1 needs at least one richText run',
    ],
    [
      () => createOdsBuffer([{ data: [[{ richText: [{} as never] }]] }]),
      'Each richText run in cell A1 needs text',
    ],
    [
      () => createOdsBuffer([{ data: [[{ formula: 5 } as never]] }]),
      'Cell A1 needs a string formula or text',
    ],
    [() => createOdsBuffer([{ data: [['x'.repeat(32768)]] }]), 'exceeds Excel limit'],
    [
      () => createOdsBuffer([{ data: [], mergeCells: ['A1:B2', 'B2:C3'] }]),
      'Merged ranges A1 and B2:C3 overlap',
    ],
    [() => createOdsBuffer([{ data: [], mergeCells: ['nope'] }]), 'Invalid range format'],
    [
      () => createOdsBuffer([{ data: [], options: { columnWidths: [300] } }]),
      'Column 1 width 300 must be from 0 to 255',
    ],
    [
      () => createOdsBuffer([{ data: [], options: { rowHeights: { 0: 500 } } }]),
      'Row 1 height 500',
    ],
    [
      () => createOdsBuffer([{ data: [], options: { rowHeights: { [-1]: 10 } as never } }]),
      'Row index -1',
    ],
    [() => createOdsBuffer([{ data: [], options: { hiddenRows: [1.5] } }]), 'Row index 1.5'],
    [
      () => createOdsBuffer([{ data: [], options: { hiddenColumns: [20000] } }]),
      'Column index 20000',
    ],
    [() => createOdsBuffer([{ data: [], options: { freezePane: { row: -1 } } }]), 'Row index -1'],
    [
      () => createOdsBuffer([{ data: [], options: { freezePane: { col: 99999 } } }]),
      'Column index 99999',
    ],
  ])('rejects bad input %#', (write, message) => {
    expect(write).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT', message: expect.stringContaining(message) })
    );
  });

  it('rejects a row past the grid', () => {
    const data: ExcelData['data'] = [];
    data[1048576] = ['x'];
    expect(() => createOdsBuffer([{ data }])).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
    expect(() => createOdsBuffer([{ data: [Array(16385).fill(1)] }])).toThrow('Column index 16384');
  });
});

describe('createOds', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('returns a Blob with the OpenDocument type', async () => {
    const blob = createOds([{ data: [['a', 1]] }], { title: 'T' });
    expect(blob.type).toBe(ODS_CONTENT_TYPE);
    const workbook = parseOds(new Uint8Array(await blob.arrayBuffer()));
    expect(values(workbook)).toEqual([['a', 1]]);
    expect(workbook.metadata.title).toBe('T');
  });

  it('throws UNSUPPORTED where Blob does not exist', () => {
    vi.stubGlobal('Blob', undefined);
    expect(() => createOds([{ data: [] }])).toThrow(
      expect.objectContaining({ code: 'UNSUPPORTED' })
    );
  });
});
