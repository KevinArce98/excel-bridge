import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  note,
  parseExcel as parseExcelWithOptions,
  readNotes,
  readProtection,
  readTables,
  table,
} from '../src';
import type { CellValue, ExcelData, SheetTable, TableOptions } from '../src';
import { buildXlsx, REL_NS, SPREADSHEET_NS } from './helpers/xlsx';

const parseExcel = (input: Parameters<typeof parseExcelWithOptions>[0]) =>
  parseExcelWithOptions(input, {
    notes: readNotes(),
    tables: readTables(),
    protection: readProtection(),
  });

const data = (): CellValue[][] => [
  ['Region', 'Units', 'Revenue'],
  ['North', 10, 100],
  ['South', 20, 250],
  [],
];

const write = (sheets: ExcelData[]) => new ExcelWriter().createWorkbookBuffer(sheets);

const files = (bytes: Uint8Array) =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([path, content]) => [path, strFromU8(content)])
  );

describe('table()', () => {
  it('normalises the range and keeps only the options given', () => {
    expect(table('c3:a1', { name: 'Sales' }).table).toEqual({ range: 'A1:C3', name: 'Sales' });
    expect(
      table('A1:C4', {
        name: '_t.2',
        style: 'TableStyleLight21',
        showRowStripes: false,
        showFirstColumn: true,
        totalsRow: { Units: 'sum', Region: { label: 'Total' } },
      }).table
    ).toEqual({
      range: 'A1:C4',
      name: '_t.2',
      style: 'TableStyleLight21',
      showRowStripes: false,
      showFirstColumn: true,
      totalsRow: { Units: 'sum', Region: { label: 'Total' } },
    });
  });

  it.each([
    [{ name: 'Has space' }, 'Invalid table name "Has space"'],
    [{ name: 'A1' }, 'Invalid table name "A1"'],
    [{ name: 'R1C1' }, 'Invalid table name'],
    [{ name: '1st' }, 'Invalid table name'],
    [{ name: 'x'.repeat(256) }, 'Invalid table name'],
    [{}, 'Invalid table name "undefined"'],
    [{ name: 'T', style: 'TableStyleMedium29' }, 'Unknown table style "TableStyleMedium29"'],
    [{ name: 'T', style: 'TableStyleDark0' }, 'Unknown table style'],
    [{ name: 'T', style: '' }, 'Unknown table style ""'],
    [{ name: 'T', style: 7 }, 'Unknown table style "7"'],
    [{ name: 'T', style: 'tablestylelight99' }, 'Unknown table style'],
    [{ name: 'T', showRowStripes: 'yes' }, 'showRowStripes of table "T" must be true or false'],
    [{ name: 'T', totalsRow: 'sum' }, 'must map column names to a function, a label or a formula'],
    [{ name: 'T', totalsRow: { Units: 'median' } }, 'Totals for column "Units" of table "T"'],
    [{ name: 'T', totalsRow: { Units: 'toString' } }, 'Totals for column "Units"'],
    [{ name: 'T', totalsRow: { Units: { text: 'x' } } }, 'Totals for column "Units"'],
  ])('rejects %j', (options, message) => {
    expect(() => table('A1:C3', options as unknown as TableOptions)).toThrow(message);
  });

  it('rejects a missing options object and too few rows', () => {
    expect(() => table('A1:C3', undefined as unknown as TableOptions)).toThrow(
      'Invalid table name'
    );
    expect(() => table('A1:C1', { name: 'T' })).toThrow(
      'Table "T" needs at least 2 rows: a header and a data row'
    );
    expect(() => table('A1:C2', { name: 'T', totalsRow: {} })).toThrow(
      'needs at least 3 rows: a header, a data row and the totals row'
    );
  });
});

describe('writing tables', () => {
  it('writes the table part, relationship, content type and tableParts', () => {
    const parts = files(
      write([{ data: data().slice(0, 3), tables: [table('A1:C3', { name: 'Sales' })] }])
    );

    expect(parts['xl/tables/table1.xml']).toBe(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="${SPREADSHEET_NS}" id="1" name="Sales" displayName="Sales" ref="A1:C3" totalsRowShown="0"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Units"/><tableColumn id="3" name="Revenue"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`
    );
    expect(XMLValidator.validate(parts['xl/tables/table1.xml'])).toBe(true);
    expect(parts['[Content_Types].xml']).toContain(
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
    );
    expect(parts['xl/worksheets/_rels/sheet1.xml.rels']).toContain(
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>'
    );
    expect(parts['xl/worksheets/sheet1.xml']).toMatch(
      /<tableParts count="1"><tablePart r:id="rId1"\/><\/tableParts>\n<\/worksheet>$/
    );
  });

  it('writes the totals row, its formulas and its label', () => {
    const parts = files(
      write([
        {
          data: data(),
          tables: [
            table('A1:C4', {
              name: 'Sales',
              style: 'TableStyleDark3',
              showColumnStripes: true,
              showLastColumn: true,
              totalsRow: { Region: { label: 'Total' }, Units: 'sum', Revenue: 'average' },
            }),
          ],
        },
      ])
    );
    const xml = parts['xl/tables/table1.xml'];

    expect(xml).toContain('ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"/>');
    expect(xml).toContain('<tableColumn id="1" name="Region" totalsRowLabel="Total"/>');
    expect(xml).toContain('<tableColumn id="2" name="Units" totalsRowFunction="sum"/>');
    expect(xml).toContain(
      '<tableStyleInfo name="TableStyleDark3" showFirstColumn="0" showLastColumn="1" showRowStripes="1" showColumnStripes="1"/>'
    );
    expect(parts['xl/worksheets/sheet1.xml']).toContain(
      '<row r="4"><c r="A4" t="inlineStr"><is><t>Total</t></is></c><c r="B4"><f>SUBTOTAL(109,Sales[Units])</f></c><c r="C4"><f>SUBTOTAL(101,Sales[Revenue])</f></c></row>'
    );
  });

  it('keeps values the caller put in the totals row and leaves the data alone', () => {
    const rows = data();
    rows[3] = ['All', null, { formula: 'SUM(C2:C3)' }];
    const before = JSON.stringify(rows);
    const sheet = files(
      write([
        {
          data: rows,
          tables: [
            table('A1:C4', {
              name: 'Sales',
              totalsRow: { Region: { label: 'Total' }, Units: 'count', Revenue: 'sum' },
            }),
          ],
        },
      ])
    )['xl/worksheets/sheet1.xml'];

    expect(sheet).toContain('<c r="A4" t="inlineStr"><is><t>All</t></is></c>');
    expect(sheet).toContain('<f>SUBTOTAL(103,Sales[Units])</f>');
    expect(sheet).toContain('<f>SUM(C2:C3)</f>');
    expect(JSON.stringify(rows)).toBe(before);
  });

  it('escapes special characters in structured references and names', () => {
    const sheet = files(
      write([
        {
          data: [['Q1 [est]', "it's #1 & <b>"], [1, 2], []],
          tables: [
            table('A1:B3', { name: 'T', totalsRow: { 'Q1 [est]': 'max', "it's #1 & <b>": 'min' } }),
          ],
        },
      ])
    );

    expect(sheet['xl/worksheets/sheet1.xml']).toContain("<f>SUBTOTAL(104,T[Q1 '[est']])</f>");
    expect(sheet['xl/worksheets/sheet1.xml']).toContain(
      "<f>SUBTOTAL(105,T[it''s '#1 &amp; &lt;b&gt;])</f>"
    );
    expect(sheet['xl/tables/table1.xml']).toContain('name="it\'s #1 &amp; &lt;b&gt;"');
  });

  it('fills totals cells of side-by-side tables on the same row', () => {
    const sheet = files(
      write([
        {
          data: [['A', 'B', 'C', 'D'], [1, 2, 3, 4], []],
          tables: [
            table('A1:B3', { name: 'Left', totalsRow: { A: 'sum' } }),
            table('C1:D3', { name: 'Right', totalsRow: { D: 'var' } }),
          ],
        },
      ])
    )['xl/worksheets/sheet1.xml'];

    expect(sheet).toContain('<c r="A3"><f>SUBTOTAL(109,Left[A])</f></c>');
    expect(sheet).toContain('<c r="D3"><f>SUBTOTAL(110,Right[D])</f></c>');
  });

  it('numbers tables across sheets and gives each its own relationship', () => {
    const parts = files(
      write([
        { data: data(), tables: [table('A1:C3', { name: 'One' })], notes: [note('E1', 'x')] },
        {
          data: [['a', 'b'], [1, 2], [], ['c', 'd'], [3, 4]],
          tables: [table('A1:B2', { name: 'Two' }), table('A4:B5', { name: 'Three' })],
        },
      ])
    );

    expect(parts['xl/tables/table3.xml']).toContain('id="3" name="Three"');
    expect(parts['xl/worksheets/sheet1.xml']).toContain(
      '<legacyDrawing r:id="rId1"/>\n  <tableParts count="1"><tablePart r:id="rId3"/></tableParts>'
    );
    expect(parts['xl/worksheets/sheet2.xml']).toContain(
      '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts>'
    );
  });

  it.each([
    [
      [
        [null, 'b'],
        [1, 2],
      ],
      'Table "T" needs a text header in A1',
    ],
    [
      [
        ['a', 5],
        [1, 2],
      ],
      'needs a text header in B1',
    ],
    [
      [
        ['a', '  '],
        [1, 2],
      ],
      'needs a text header in B1',
    ],
    [
      [
        ['a', { formula: '"b"' }],
        [1, 2],
      ],
      'needs a text header in B1',
    ],
    [
      [
        ['Name', 'name'],
        [1, 2],
      ],
      'Table "T" has two columns named "name"',
    ],
  ])('rejects headers %j', (rows, message) => {
    expect(() =>
      write([{ data: rows as CellValue[][], tables: [table('A1:B2', { name: 'T' })] }])
    ).toThrow(message);
  });

  it('accepts { text } headers', () => {
    expect(() =>
      write([
        {
          data: [
            [{ text: 'a' }, 'b'],
            [1, 2],
          ],
          tables: [table('A1:B2', { name: 'T' })],
        },
      ])
    ).not.toThrow();
  });

  it.each([
    [
      { tables: [table('A1:C3', { name: 'A' }), table('C3:D4', { name: 'B' })] },
      'Table "B" overlaps another table',
    ],
    [
      { tables: [table('A1:C3', { name: 'A' })], options: { autoFilter: { range: 'B2:B9' } } },
      'Table "A" overlaps the sheet autoFilter',
    ],
    [
      { tables: [table('A1:C3', { name: 'A' })], mergeCells: ['C3:D3'] },
      'overlaps merged cells C3:D3',
    ],
    [
      { tables: [table('A1:C3', { name: 'A' }), table('E1:F3', { name: 'a' })] },
      'Two tables are named "a"',
    ],
  ])('rejects overlaps and duplicate names %#', (sheet, message) => {
    const input = {
      data: [['a', 'b', 'c', 'd', 'e', 'f'], [1, 2, 3, 4, 5, 6], [], [7, 8]],
      ...sheet,
    };
    expect(() => write([input as ExcelData])).toThrow(message);
  });

  it('rejects a duplicate name on another sheet, a missing totals column and stray entries', () => {
    expect(() =>
      write([
        { data: data(), tables: [table('A1:C3', { name: 'Sales' })] },
        { data: data(), tables: [table('A1:C3', { name: 'SALES' })] },
      ])
    ).toThrow('Two tables are named "SALES"');
    expect(() =>
      write([{ data: data(), tables: [table('A1:C4', { name: 'T', totalsRow: { Unit: 'sum' } })] }])
    ).toThrow('Table "T" has no column "Unit"');
    expect(() =>
      write([{ data: data(), tables: [{ table: {} } as unknown as SheetTable] }])
    ).toThrow('Create each entry of tables with table()');
  });

  it('finds headers on a sheet without data', () => {
    expect(() =>
      write([
        { data: undefined as unknown as CellValue[][], tables: [table('A1:B2', { name: 'T' })] },
      ])
    ).toThrow('needs a text header in A1');
  });
});

describe('reading tables', () => {
  it('reads the definition back, without defaults', () => {
    const sheet = parseExcel(
      write([
        {
          data: data(),
          tables: [
            table('A1:C4', {
              name: 'Sales',
              style: 'TableStyleLight9',
              showRowStripes: false,
              showFirstColumn: true,
              totalsRow: { Region: { label: 'Total' }, Revenue: 'stdDev' },
            }),
          ],
        },
      ])
    ).sheets[0];

    expect(sheet.tables).toEqual([
      {
        range: 'A1:C4',
        name: 'Sales',
        style: 'TableStyleLight9',
        showFirstColumn: true,
        showRowStripes: false,
        totalsRow: { Region: { label: 'Total' }, Revenue: 'stdDev' },
      },
    ]);
    expect(sheet.data[3][2]).toMatchObject({ formula: 'SUBTOTAL(107,Sales[Revenue])' });
  });

  const foreign = (tableXml: string, tablePart = '<tablePart r:id="rId1"/>') =>
    buildXlsx(`<sheetData/><tableParts>${tablePart}</tableParts>`, {
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table9.xml"/></Relationships>`
      ),
      'xl/tables/table9.xml': strToU8(tableXml),
    });

  it('reads tables written by other tools', () => {
    const bytes = foreign(
      `<table xmlns="${SPREADSHEET_NS}" id="9" name="Table9" displayName="Sales" ref="A1:B3" totalsRowCount="1"><tableColumns count="2"><tableColumn id="1" name="Line_x000a_two" totalsRowFunction="custom"/><tableColumn id="2" name="B" totalsRowFunction="none"/></tableColumns><tableStyleInfo name="MyCustomStyle" showRowStripes="1"/></table>`
    );

    expect(parseExcel(bytes).sheets[0].tables).toEqual([
      { range: 'A1:B3', name: 'Sales', style: 'MyCustomStyle', totalsRow: {} },
    ]);
  });

  it.each([
    [`<table xmlns="${SPREADSHEET_NS}" name="T" ref="A1:B3" headerRowCount="0"/>`],
    [`<table xmlns="${SPREADSHEET_NS}" name="T"/>`],
    [`<table xmlns="${SPREADSHEET_NS}" ref="A1:B2"/>`],
    ['<table><broken'],
  ])('skips a table it cannot model: %s', xml => {
    expect(parseExcel(foreign(xml)).sheets[0]).not.toHaveProperty('tables');
  });

  it('skips a tablePart without a relationship', () => {
    const xml = `<table xmlns="${SPREADSHEET_NS}" name="T" ref="A1:B2"/>`;

    expect(parseExcel(foreign(xml, '<tablePart r:id="rId7"/>')).sheets[0]).not.toHaveProperty(
      'tables'
    );
    expect(parseExcel(foreign(xml)).sheets[0].tables).toEqual([
      { range: 'A1:B2', name: 'T', style: 'none' },
    ]);
  });
});

describe('tables in a Workbook', () => {
  const source = () =>
    write([
      {
        data: data(),
        tables: [
          table('A1:C4', {
            name: 'Sales',
            style: 'TableStyleMedium7',
            totalsRow: { Region: { label: 'Total' }, Units: 'sum' },
          }),
        ],
        options: { name: 'S' },
      },
      { data: [['x']], options: { name: 'Other' } },
    ]);

  it('keeps tables and their totals formulas through a round trip', () => {
    const bytes = Workbook.fromBuffer(source()).toBuffer();
    const parsed = parseExcel(bytes).sheets[0];

    expect(parsed.tables).toEqual([
      {
        range: 'A1:C4',
        name: 'Sales',
        style: 'TableStyleMedium7',
        totalsRow: { Region: { label: 'Total' }, Units: 'sum' },
      },
    ]);
    expect(parsed.data[3][1]).toMatchObject({ formula: 'SUBTOTAL(109,Sales[Units])' });
    expect(files(bytes)['xl/tables/table1.xml']).toBe(files(source())['xl/tables/table1.xml']);
  });

  it('adds, lists and removes tables', () => {
    const workbook = Workbook.fromBuffer(source());
    workbook.setCellValue('Other', 1, 0, 1);
    workbook.addTable('Other', 'A1:A2', { name: 'Small' });

    expect(() => workbook.addTable('Other', 'A1:A2', { name: 'sales' })).toThrow(
      'A table named "sales" already exists'
    );
    expect(() => workbook.addTable('Other', 'A1', { name: 'Bad' })).toThrow('at least 2 rows');

    const [listed] = workbook.getTables('S');
    if (listed.totalsRow) listed.totalsRow.Units = 'max';
    expect(workbook.getTables('S')[0].totalsRow).toEqual({
      Region: { label: 'Total' },
      Units: 'sum',
    });
    expect(workbook.getTables('Other')).toEqual([{ range: 'A1:A2', name: 'Small' }]);

    workbook.removeTable('S', 'SALES');
    const parsed = parseExcel(workbook.toBuffer());
    expect(parsed.sheets[0]).not.toHaveProperty('tables');
    expect(parsed.sheets[1].tables).toEqual([{ range: 'A1:A2', name: 'Small' }]);
  });

  it('builds the column names from the current header cells', () => {
    const workbook = Workbook.fromBuffer(source());
    workbook.setCellValue('S', 0, 2, 'Income');

    expect(files(workbook.toBuffer())['xl/tables/table1.xml']).toContain('name="Income"');
  });

  it('drops a loaded table it could not write', () => {
    const bytes = buildXlsx('<sheetData/><tableParts><tablePart r:id="rId1"/></tableParts>', {
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>`
      ),
      'xl/tables/table1.xml': strToU8(
        `<table xmlns="${SPREADSHEET_NS}" name="Has space" ref="A1:B3"/>`
      ),
    });

    expect(Workbook.fromBuffer(bytes).getTables('S')).toEqual([]);
  });
});
