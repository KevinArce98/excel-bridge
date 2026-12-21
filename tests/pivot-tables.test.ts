import { describe, expect, it } from 'vitest';
import { ALL_PARTS } from './helpers/workbook-parts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  parseExcel as parseExcelWithOptions,
  pivotTable,
  readPivotTables,
  table,
} from '../src';
import type { CellValue, ExcelData, ParsedSheet, PivotTableOptions, SheetPivotTable } from '../src';
import { buildXlsx, REL_NS, SPREADSHEET_NS } from './helpers/xlsx';

const parseExcel = (input: Uint8Array) =>
  parseExcelWithOptions(input, { pivotTables: readPivotTables() });

const write = (sheets: ExcelData[]) => new ExcelWriter().createWorkbookBuffer(sheets);

const files = (bytes: Uint8Array) =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([path, content]) => [path, strFromU8(content)])
  );

const sales = (): CellValue[][] => [
  ['Region', 'Product', 'Year', 'Sales'],
  ['West', 'Apples', 2024, 100],
  ['East', 'Pears', 2023, 50],
  ['East', 'Apples', 2024, 70],
  ['West', 'Pears', 2023, 30],
  ['East', 'Apples', 2023, 20],
];

const base: PivotTableOptions = {
  name: 'Totals',
  source: 'Data!A1:D6',
  target: 'A1',
  rows: ['Region'],
  values: [{ field: 'Sales' }],
};

const withPivots = (pivots: SheetPivotTable[], data: CellValue[][] = []): Uint8Array =>
  write([
    { data: sales(), options: { name: 'Data' } },
    { data, pivotTables: pivots, options: { name: 'Report' } },
  ]);

const grid = (sheet: ParsedSheet): CellValue[][] =>
  sheet.data.map(row => row.map(cell => (cell.type === 'empty' ? null : cell.value)));

const block = (
  sheet: ParsedSheet,
  top: number,
  left: number,
  rows: number,
  cols: number
): CellValue[][] =>
  Array.from({ length: rows }, (_, row) =>
    Array.from({ length: cols }, (_, col) => {
      const cell = sheet.data[top + row]?.[left + col];
      return !cell || cell.type === 'empty' ? null : cell.value;
    })
  );

describe('pivotTable()', () => {
  it('fills the defaults and normalises the source and target', () => {
    expect(pivotTable({ ...base, target: '$c$3' }).pivotTable).toEqual({
      name: 'Totals',
      source: "'Data'!A1:D6",
      target: 'C3',
      rows: ['Region'],
      columns: [],
      values: [{ field: 'Sales', summarize: 'sum', name: 'Sum of Sales' }],
      filters: [],
    });
    expect(
      pivotTable({
        ...base,
        source: "'It''s'!$D$6:A1",
        columns: ['Year'],
        filters: ['Product'],
        values: [
          { field: 'Sales', summarize: 'countNums' },
          { field: 'Sales', summarize: 'stdDevp', name: 'Spread', numberFormat: '0.0' },
        ],
        style: 'PivotStyleDark28',
        showGrandTotals: false,
      }).pivotTable
    ).toEqual({
      name: 'Totals',
      source: "'It''s'!A1:D6",
      target: 'A1',
      rows: ['Region'],
      columns: ['Year'],
      values: [
        { field: 'Sales', summarize: 'countNums', name: 'Count of Sales' },
        { field: 'Sales', summarize: 'stdDevp', name: 'Spread', numberFormat: '0.0' },
      ],
      filters: ['Product'],
      style: 'PivotStyleDark28',
      showGrandTotals: false,
    });
    expect(
      pivotTable({ ...base, style: 'PivotStyleLight16', showGrandTotals: true }).pivotTable
    ).not.toHaveProperty('style');
  });

  it.each<[Partial<PivotTableOptions> | null, string]>([
    [null, 'A pivot table needs a name'],
    [{ name: ' ' }, 'A pivot table needs a name'],
    [{ name: 'x'.repeat(256) }, 'A pivot table needs a name'],
    [{ source: 'A1:D6' }, 'must be a range on a named sheet'],
    [{ source: 5 as unknown as string }, 'must be a range on a named sheet'],
    [{ source: 'Data!A1:D1' }, 'needs a header row and at least one row of data'],
    [{ source: 'Data!nope' }, 'Invalid range format'],
    [{ target: 'A1:B2' }, 'must be one cell, not A1:B2'],
    [{ rows: [] }, 'rows of pivot table "Totals" must be a non-empty array'],
    [{ rows: 'Region' as unknown as string[] }, 'must be a non-empty array'],
    [{ columns: [''] }, 'columns of pivot table "Totals" must be an array'],
    [{ filters: [1 as unknown as string] }, 'filters of pivot table "Totals" must be an array'],
    [{ columns: ['Region'] }, 'Field "Region" is used twice'],
    [{ values: [] }, 'needs at least one entry in values'],
    [{ values: [null as never] }, 'Each value of pivot table "Totals" needs a field'],
    [{ values: [{ field: 'Sales', summarize: 'median' as never }] }, 'Unknown summarize "median"'],
    [{ values: [{ field: 'Sales', name: '' }] }, 'A value name in pivot table "Totals"'],
    [{ values: [{ field: 'Sales', numberFormat: '' }] }, 'numberFormat of a value'],
    [
      { values: [{ field: 'Sales' }, { field: 'Units', name: 'sum of sales' }] },
      'has two values named "sum of sales"',
    ],
    [{ style: 'PivotStyleLight29' as never }, 'Unknown pivot table style'],
    [{ style: 'TableStyleLight1' as never }, 'Unknown pivot table style'],
    [{ showGrandTotals: 'no' as never }, 'showGrandTotals of pivot table "Totals"'],
  ])('rejects bad options %#', (change, message) => {
    expect(() =>
      pivotTable(change === null ? (null as never) : ({ ...base, ...change } as PivotTableOptions))
    ).toThrow(message);
  });
});

describe('writing pivot tables', () => {
  const bytes = withPivots([
    pivotTable(base),
    pivotTable({
      name: 'ByYear',
      source: 'Data!A1:D6',
      target: 'E3',
      rows: ['Region'],
      columns: ['Year'],
      filters: ['Product'],
      values: [
        { field: 'Sales', numberFormat: '#,##0.00' },
        { field: 'Sales', summarize: 'count' },
      ],
      style: 'PivotStyleMedium9',
    }),
  ]);
  const parts = files(bytes);

  it('writes every part well-formed, with a content type and a relationship', () => {
    for (const path of Object.keys(parts).filter(name => /pivot/.test(name))) {
      expect(XMLValidator.validate(parts[path]), path).toBe(true);
    }
    for (const number of [1, 2]) {
      for (const [path, type] of [
        [`xl/pivotCache/pivotCacheDefinition${number}.xml`, 'pivotCacheDefinition'],
        [`xl/pivotCache/pivotCacheRecords${number}.xml`, 'pivotCacheRecords'],
        [`xl/pivotTables/pivotTable${number}.xml`, 'pivotTable'],
      ]) {
        expect(parts['[Content_Types].xml']).toContain(
          `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${type}+xml"/>`
        );
      }
      expect(parts['xl/worksheets/_rels/sheet2.xml.rels']).toContain(
        `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable${number}.xml"`
      );
      expect(parts[`xl/pivotTables/_rels/pivotTable${number}.xml.rels`]).toContain(
        `Target="../pivotCache/pivotCacheDefinition${number}.xml"`
      );
      expect(parts[`xl/pivotCache/_rels/pivotCacheDefinition${number}.xml.rels`]).toContain(
        `Target="pivotCacheRecords${number}.xml"`
      );
    }
    expect(parts['xl/_rels/workbook.xml.rels']).toContain(
      '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>\n  <Relationship Id="rId5"'
    );
    expect(parts['xl/workbook.xml']).toContain(
      '<calcPr calcId="162913" fullCalcOnLoad="1"/>\n  <pivotCaches><pivotCache cacheId="1" r:id="rId4"/><pivotCache cacheId="2" r:id="rId5"/></pivotCaches>\n</workbook>'
    );
    expect(parts['xl/worksheets/sheet2.xml']).not.toContain('xmlns:r');
  });

  it('writes the cache with shared items, statistics and records', () => {
    const cache = parts['xl/pivotCache/pivotCacheDefinition2.xml'];

    expect(cache).toContain('r:id="rId1" refreshOnLoad="1"');
    expect(cache).toContain('recordCount="5"');
    expect(cache).toContain('<worksheetSource ref="A1:D6" sheet="Data"/>');
    expect(cache).toContain(
      '<cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="West"/><s v="East"/></sharedItems></cacheField>'
    );
    expect(cache).toContain(
      '<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="2023" maxValue="2024" count="2"><n v="2024"/><n v="2023"/></sharedItems>'
    );
    expect(cache).toContain(
      '<cacheField name="Sales" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="20" maxValue="100"/>'
    );
    expect(parts['xl/pivotCache/pivotCacheRecords2.xml']).toContain(
      'count="5"><r><x v="0"/><x v="0"/><x v="0"/><n v="100"/></r><r><x v="1"/><x v="1"/><x v="1"/><n v="50"/></r>'
    );
    expect(parts['xl/pivotCache/pivotCacheDefinition1.xml']).toContain(
      '<cacheField name="Year" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="2023" maxValue="2024"/>'
    );
  });

  it('writes the pivot table definition with sorted items and computed row and column items', () => {
    const definition = parts['xl/pivotTables/pivotTable2.xml'];

    expect(definition).toContain('name="ByYear" cacheId="2"');
    expect(definition).toContain(
      '<location ref="E5:K10" firstHeaderRow="1" firstDataRow="3" firstDataCol="1" rowPageCount="1" colPageCount="1"/>'
    );
    expect(definition).toContain(
      '<pivotField axis="axisRow" showAll="0"><items count="3"><item x="1"/><item x="0"/><item t="default"/></items></pivotField>'
    );
    expect(definition).toContain('<pivotField axis="axisPage" showAll="0">');
    expect(definition).toContain('<pivotField axis="axisCol" showAll="0">');
    expect(definition).toContain('<pivotField dataField="1" showAll="0"/>');
    expect(definition).toContain('<rowFields count="1"><field x="0"/></rowFields>');
    expect(definition).toContain(
      '<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>'
    );
    expect(definition).toContain('<colFields count="2"><field x="2"/><field x="-2"/></colFields>');
    expect(definition).toContain(
      '<colItems count="6"><i><x/><x/></i><i r="1" i="1"><x v="1"/></i><i><x v="1"/><x/></i><i r="1" i="1"><x v="1"/></i><i t="grand"><x/></i><i t="grand" i="1"><x v="1"/></i></colItems>'
    );
    expect(definition).toContain(
      '<pageFields count="1"><pageField fld="1" hier="-1"/></pageFields>'
    );
    expect(definition).toContain(
      '<dataField name="Sum of Sales" fld="3" baseField="0" baseItem="0" numFmtId="164"/><dataField name="Count of Sales" fld="3" subtotal="count" baseField="0" baseItem="0"/>'
    );
    expect(definition).toContain('<pivotTableStyleInfo name="PivotStyleMedium9"');
    expect(parts['xl/styles.xml']).toContain('<numFmt numFmtId="164" formatCode="#,##0.00"/>');
    expect(parts['xl/pivotTables/pivotTable1.xml']).toContain(
      '<location ref="A1:B4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
    );
    expect(parts['xl/pivotTables/pivotTable1.xml']).toContain(
      '<colItems count="1"><i/></colItems>'
    );
    expect(parts['xl/pivotTables/pivotTable1.xml']).not.toContain('colFields');
  });

  it('renders the values a refresh would show into the target cells', () => {
    const sheet = parseExcelWithOptions(bytes).sheets[1];

    expect(block(sheet, 0, 0, 4, 2)).toEqual([
      ['Row Labels', 'Sum of Sales'],
      ['East', 140],
      ['West', 130],
      ['Grand Total', 270],
    ]);
    expect(block(sheet, 2, 4, 8, 7)).toEqual([
      ['Product', '(All)', null, null, null, null, null],
      [null, null, null, null, null, null, null],
      [null, 'Column Labels', null, null, null, null, null],
      [null, 2023, null, 2024, null, 'Total Sum of Sales', 'Total Count of Sales'],
      [
        'Row Labels',
        'Sum of Sales',
        'Count of Sales',
        'Sum of Sales',
        'Count of Sales',
        null,
        null,
      ],
      ['East', 70, 2, 70, 1, 140, 3],
      ['West', 30, 1, 100, 1, 130, 2],
      ['Grand Total', 100, 3, 170, 2, 270, 5],
    ]);
    expect(sheet.data).toHaveLength(10);
    expect(sheet.styles?.['7-5']).toMatchObject({ numberFormat: '#,##0.00' });
    expect(sheet.styles?.['7-6']).toBeUndefined();
  });

  it('nests row fields with indents and adds subtotal columns for outer column fields', () => {
    const rows = withPivots([
      pivotTable({ ...base, rows: ['Region', 'Product'], columns: ['Year'] }),
    ]);
    const sheet = parseExcelWithOptions(rows).sheets[1];

    expect(block(sheet, 0, 0, 9, 4)).toEqual([
      ['Sum of Sales', 'Column Labels', null, null],
      ['Row Labels', 2023, 2024, 'Grand Total'],
      ['East', 70, 70, 140],
      ['Apples', 20, 70, 90],
      ['Pears', 50, null, 50],
      ['West', 30, 100, 130],
      ['Apples', null, 100, 100],
      ['Pears', 30, null, 30],
      ['Grand Total', 100, 170, 270],
    ]);
    expect(sheet.styles?.['3-0']).toMatchObject({ indent: 1 });
    expect(sheet.styles?.['2-0']).toBeUndefined();
    expect(files(rows)['xl/pivotTables/pivotTable1.xml']).toContain(
      '<rowItems count="7"><i><x/></i><i r="1"><x/></i><i r="1"><x v="1"/></i><i><x v="1"/></i><i r="1"><x/></i><i r="1"><x v="1"/></i><i t="grand"><x/></i></rowItems>'
    );

    const nested = withPivots([
      pivotTable({
        ...base,
        rows: ['Product'],
        columns: ['Region', 'Year'],
        showGrandTotals: false,
      }),
    ]);
    expect(block(parseExcelWithOptions(nested).sheets[1], 0, 0, 5, 7)).toEqual([
      ['Sum of Sales', 'Column Labels', null, null, null, null, null],
      [null, 'East', null, 'East Total', 'West', null, 'West Total'],
      ['Row Labels', 2023, 2024, null, 2023, 2024, null],
      ['Apples', 20, 70, 90, null, 100, 100],
      ['Pears', 50, null, 50, 30, null, 30],
    ]);
    const definition = files(nested)['xl/pivotTables/pivotTable1.xml'];
    expect(definition).toContain('rowGrandTotals="0" colGrandTotals="0"');
    expect(definition).toContain(
      '<colItems count="6"><i><x/><x/></i><i r="1"><x v="1"/></i><i t="default"><x/></i><i><x v="1"/><x/></i><i r="1"><x v="1"/></i><i t="default"><x v="1"/></i></colItems>'
    );
  });

  it('labels subtotals per value when there are several values and outer column fields', () => {
    const bytes = withPivots([
      pivotTable({
        ...base,
        columns: ['Product', 'Year'],
        values: [
          { field: 'Sales', summarize: 'max' },
          { field: 'Sales', summarize: 'min' },
        ],
      }),
    ]);
    const sheet = parseExcelWithOptions(bytes).sheets[1];

    expect(block(sheet, 0, 0, 6, 13)).toEqual([
      [null, 'Column Labels', ...Array(11).fill(null)],
      [
        null,
        'Apples',
        null,
        null,
        null,
        'Apples Max of Sales',
        'Apples Min of Sales',
        'Pears',
        null,
        'Pears Max of Sales',
        'Pears Min of Sales',
        'Total Max of Sales',
        'Total Min of Sales',
      ],
      [null, 2023, null, 2024, null, null, null, 2023, null, null, null, null, null],
      [
        'Row Labels',
        'Max of Sales',
        'Min of Sales',
        'Max of Sales',
        'Min of Sales',
        null,
        null,
        'Max of Sales',
        'Min of Sales',
        null,
        null,
        null,
        null,
      ],
      ['East', 20, 20, 70, 70, 70, 20, 50, 50, 50, 50, 70, 20],
      ['West', null, null, 100, 100, 100, 100, 30, 30, 30, 30, 100, 30],
    ]);
    expect(files(bytes)['xl/pivotTables/pivotTable1.xml']).toContain(
      '<colItems count="12"><i><x/><x/><x/></i><i r="2" i="1"><x v="1"/></i><i r="1"><x v="1"/><x/></i><i r="2" i="1"><x v="1"/></i><i t="default"><x/></i><i t="default" i="1"><x/></i>'
    );
  });

  it('puts several values side by side without column fields', () => {
    const bytes = withPivots([
      pivotTable({
        ...base,
        values: [
          { field: 'Sales', summarize: 'average' },
          { field: 'Product', summarize: 'count' },
        ],
      }),
    ]);

    expect(grid(parseExcelWithOptions(bytes).sheets[1])).toEqual([
      ['Row Labels', 'Average of Sales', 'Count of Product'],
      ['East', 140 / 3, 3],
      ['West', 65, 2],
      ['Grand Total', 54, 5],
    ]);
    expect(files(bytes)['xl/pivotTables/pivotTable1.xml']).toContain(
      '<location ref="A1:C4" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>'
    );
    expect(files(bytes)['xl/pivotTables/pivotTable1.xml']).toContain(
      '<colFields count="1"><field x="-2"/></colFields><colItems count="2"><i><x/></i><i i="1"><x v="1"/></i></colItems>'
    );
  });

  it('computes every summary, with Excel results for groups without numbers', () => {
    const data: CellValue[][] = [
      ['Key', 'Value'],
      ['a', 2],
      ['a', 4],
      ['a', 'text'],
      ['b', 'only text'],
      ['c', 5],
    ];
    const summaries = [
      'sum',
      'count',
      'average',
      'max',
      'min',
      'product',
      'countNums',
      'stdDev',
      'stdDevp',
      'var',
      'varp',
    ] as const;
    const sheet = parseExcelWithOptions(
      write([
        { data, options: { name: 'Data' } },
        {
          data: [],
          pivotTables: [
            pivotTable({
              name: 'All',
              source: 'Data!A1:B6',
              target: 'A1',
              rows: ['Key'],
              values: summaries.map(summarize => ({
                field: 'Value',
                summarize,
                ...(summarize === 'countNums' ? { name: 'Numbers' } : {}),
              })),
            }),
          ],
        },
      ])
    ).sheets[1];

    const div = '#DIV/0!';
    expect(grid(sheet).slice(1)).toEqual([
      ['a', 6, 3, 3, 4, 2, 8, 2, Math.SQRT2, 1, 2, 1],
      ['b', 0, 1, div, 0, 0, 0, 0, div, div, div, div],
      ['c', 5, 1, 5, 5, 5, 5, 1, div, 0, div, 0],
      [
        'Grand Total',
        11,
        5,
        11 / 3,
        5,
        2,
        40,
        3,
        Math.sqrt(7 / 3),
        Math.sqrt(14 / 9),
        7 / 3,
        14 / 9,
      ],
    ]);
  });

  it('caches every kind of value and sorts items the way Excel does', () => {
    const date = new Date(2024, 0, 15);
    const later = new Date(2024, 5, 1, 12, 30);
    const data: CellValue[][] = [
      ['Mixed', 'When', 'Long', 'Amount'],
      ['beta', date, 'x'.repeat(300), 1.5],
      [3, later, { richText: [{ text: 'rich' }] }, { formula: 'A1', result: 2 }],
      [true, null, '', { error: '#N/A' }],
      [{ error: '#N/A' }, date, { formula: 'B1' }, -1],
      ['Alpha', later, { text: 'plain' }, null],
      [null, date, 'rich', 4],
    ];
    const bytes = write([
      { data, options: { name: 'Data' } },
      {
        data: [],
        pivotTables: [
          pivotTable({
            name: 'Kinds',
            source: 'Data!A1:D7',
            target: 'A1',
            rows: ['Mixed'],
            columns: ['When'],
            values: [{ field: 'Amount' }],
          }),
        ],
      },
    ]);
    const cache = files(bytes)['xl/pivotCache/pivotCacheDefinition1.xml'];

    expect(cache).toContain(
      '<cacheField name="Mixed" numFmtId="0"><sharedItems containsBlank="1" containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="3" maxValue="3" count="6"><s v="beta"/><n v="3"/><b v="1"/><e v="#N/A"/><s v="Alpha"/><m/></sharedItems>'
    );
    expect(cache).toContain(
      '<cacheField name="When" numFmtId="14"><sharedItems containsNonDate="0" containsDate="1" containsString="0" containsBlank="1" minDate="2024-01-15T00:00:00" maxDate="2024-06-01T12:30:00" count="3"><d v="2024-01-15T00:00:00"/><d v="2024-06-01T12:30:00"/><m/></sharedItems>'
    );
    expect(cache).toContain('longText="1" count="4"');
    expect(cache).toContain(
      '<cacheField name="Amount" numFmtId="0"><sharedItems containsString="0" containsBlank="1" containsMixedTypes="1" containsNumber="1" minValue="-1" maxValue="4" count="6"><n v="1.5"/><n v="2"/><e v="#N/A"/><n v="-1"/><m/><n v="4"/></sharedItems>'
    );

    const sheet = parseExcelWithOptions(bytes).sheets[1];
    expect(block(sheet, 0, 0, 9, 1).flat()).toEqual([
      'Sum of Amount',
      'Row Labels',
      3,
      'Alpha',
      'beta',
      true,
      '#N/A',
      '(blank)',
      'Grand Total',
    ]);
    expect(block(sheet, 1, 1, 1, 4)[0]).toEqual([date, later, '(blank)', 'Grand Total']);
    expect(block(sheet, 2, 1, 7, 4)).toEqual([
      [null, 2, null, 2],
      [null, null, null, null],
      [1.5, null, null, 1.5],
      [null, null, '#N/A', '#N/A'],
      [-1, null, null, -1],
      [4, null, null, 4],
      [4.5, 2, '#N/A', '#N/A'],
    ]);
  });

  it('sorts and labels booleans, errors, dates and blanks in outer column fields', () => {
    const day = new Date(2024, 0, 15);
    const data: CellValue[][] = [
      ['Kind', 'Year', 'Amount'],
      [true, 2024, 1],
      [{ error: '#REF!' }, 2024, 2],
      [false, 2024, 3],
      [{ error: '#N/A' }, 2024, 4],
      [day, 2024, 5],
      [null, 2024, 6],
      ['text', 2024, 7],
    ];
    const sheet = parseExcelWithOptions(
      write([
        { data, options: { name: 'Data' } },
        {
          data: [],
          pivotTables: [
            pivotTable({
              name: 'Kinds',
              source: 'Data!A1:C8',
              target: 'A1',
              rows: ['Amount'],
              columns: ['Kind', 'Year'],
              values: [{ field: 'Year', summarize: 'count' }],
            }),
          ],
        },
      ])
    ).sheets[1];

    expect(block(sheet, 1, 1, 1, 15)[0].filter(value => value !== null)).toEqual([
      day,
      '2024-01-15 Total',
      'text',
      'text Total',
      false,
      'FALSE Total',
      true,
      'TRUE Total',
      '#N/A',
      '#N/A Total',
      '#REF!',
      '#REF! Total',
      '(blank)',
      '(blank) Total',
      'Grand Total',
    ]);
  });

  it('keeps the data of a table on the same sheet and refuses to cover cells', () => {
    const data: CellValue[][] = [['Item', 'Qty'], ['x', 1], ['y', 2], []];
    const bytes = write([
      {
        data,
        tables: [table('A1:B4', { name: 'Items', totalsRow: { Qty: 'sum' } })],
        pivotTables: [
          pivotTable({
            name: 'Qty',
            source: 'Sheet1!A1:B3',
            target: 'D1',
            rows: ['Item'],
            values: [{ field: 'Qty' }],
          }),
        ],
      },
    ]);
    const sheet = parseExcelWithOptions(bytes).sheets[0];

    expect(sheet.data[3][1]).toMatchObject({ formula: 'SUBTOTAL(109,Items[Qty])' });
    expect(grid(sheet)[3].slice(3)).toEqual(['Grand Total', 3]);
  });

  it.each<[string, () => ExcelData[]]>([
    [
      'reads from sheet "Missing", which this workbook does not have',
      () => [{ data: [], pivotTables: [pivotTable({ ...base, source: 'Missing!A1:D6' })] }],
    ],
    [
      'needs a text header in Data!C1',
      () => [
        {
          data: [
            ['Region', 'Sales', 5],
            ['a', 1, 2],
          ],
          options: { name: 'Data' },
        },
        { data: [], pivotTables: [pivotTable({ ...base, source: 'Data!A1:C2' })] },
      ],
    ],
    [
      'has two columns named "sales"',
      () => [
        {
          data: [
            ['Sales', 'sales'],
            [1, 2],
          ],
          options: { name: 'Data' },
        },
        { data: [], pivotTables: [pivotTable({ ...base, source: 'Data!A1:B2' })] },
      ],
    ],
    [
      'has no field "Units": its source header has "Region", "Product", "Year", "Sales"',
      () => [
        { data: sales(), options: { name: 'Data' } },
        { data: [], pivotTables: [pivotTable({ ...base, values: [{ field: 'Units' }] })] },
      ],
    ],
    [
      'The value name "sales" in pivot table "Totals" is also a field name',
      () => [
        { data: sales(), options: { name: 'Data' } },
        {
          data: [],
          pivotTables: [pivotTable({ ...base, values: [{ field: 'Sales', name: 'sales' }] })],
        },
      ],
    ],
    [
      'needs A1:B4 empty, but B3 holds a value',
      () => [
        { data: sales(), options: { name: 'Data' } },
        { data: [[], [], [null, 'x']], pivotTables: [pivotTable(base)] },
      ],
    ],
    [
      'overlaps merged cells B2:C2',
      () => [
        { data: sales(), options: { name: 'Data' } },
        { data: [], mergeCells: ['B2:C2'], pivotTables: [pivotTable(base)] },
      ],
    ],
    [
      'overlaps the sheet autoFilter',
      () => [
        { data: sales(), options: { name: 'Data' } },
        { data: [], options: { autoFilter: { range: 'B1:B9' } }, pivotTables: [pivotTable(base)] },
      ],
    ],
    [
      'overlaps pivot table "Totals"',
      () => [
        { data: sales(), options: { name: 'Data' } },
        {
          data: [],
          pivotTables: [pivotTable(base), pivotTable({ ...base, name: 'Other', target: 'B4' })],
        },
      ],
    ],
    [
      'Two pivot tables on one sheet are named "totals"',
      () => [
        { data: sales(), options: { name: 'Data' } },
        {
          data: [],
          pivotTables: [pivotTable(base), pivotTable({ ...base, name: 'totals', target: 'H1' })],
        },
      ],
    ],
    [
      'does not fit on the sheet from XFD1',
      () => [
        { data: sales(), options: { name: 'Data' } },
        { data: [], pivotTables: [pivotTable({ ...base, target: 'XFD1' })] },
      ],
    ],
    [
      'Create each entry of pivotTables with pivotTable()',
      () => [
        {
          data: [],
          pivotTables: [{ pivotTable: pivotTable(base).pivotTable } as unknown as SheetPivotTable],
        },
      ],
    ],
  ])('throws when the pivot table %s', (message, sheets) => {
    expect(() => write(sheets())).toThrow(message);
  });

  it('refuses to cover an Excel table', () => {
    expect(() =>
      write([
        { data: sales(), options: { name: 'Data' } },
        {
          data: [['A'], [1]],
          tables: [table('A1:A2', { name: 'T' })],
          pivotTables: [pivotTable({ ...base, target: 'A1' })],
        },
      ])
    ).toThrow('overlaps table "T"');
  });

  it('numbers pivot parts across sheets and appends to one pivotCaches list', () => {
    const parts = files(
      write([
        { data: sales(), options: { name: 'Data' } },
        { data: [], pivotTables: [pivotTable(base)] },
        { data: [], pivotTables: [pivotTable({ ...base, rows: ['Year'] })] },
      ])
    );

    expect(parts['xl/worksheets/_rels/sheet3.xml.rels']).toContain(
      '../pivotTables/pivotTable2.xml'
    );
    expect(parts['xl/workbook.xml'].match(/<pivotCaches>/g)).toHaveLength(1);
    expect(parts['xl/workbook.xml']).toContain(
      '<pivotCache cacheId="1" r:id="rId5"/><pivotCache cacheId="2" r:id="rId6"/>'
    );
  });

  it('escapes names and text in attributes', () => {
    const parts = files(
      write([
        {
          data: [
            ['A "b"\n<c>', 'V'],
            ['x & y\ttab', 1],
          ],
          options: { name: 'Q & A' },
        },
        {
          data: [],
          pivotTables: [
            pivotTable({
              name: 'P "1"',
              source: "'Q & A'!A1:B2",
              target: 'A1',
              rows: ['A "b"\n<c>'],
              values: [{ field: 'V', name: 'Total <V>' }],
            }),
          ],
        },
      ])
    );

    expect(parts['xl/pivotCache/pivotCacheDefinition1.xml']).toContain(
      '<worksheetSource ref="A1:B2" sheet="Q &amp; A"/>'
    );
    expect(parts['xl/pivotCache/pivotCacheDefinition1.xml']).toContain(
      'name="A &quot;b&quot;&#10;&lt;c&gt;"'
    );
    expect(parts['xl/pivotCache/pivotCacheDefinition1.xml']).toContain('<s v="x &amp; y&#9;tab"/>');
    expect(parts['xl/pivotTables/pivotTable1.xml']).toContain('name="P &quot;1&quot;"');
    expect(parts['xl/pivotTables/pivotTable1.xml']).toContain('name="Total &lt;V&gt;"');
    for (const path of Object.keys(parts).filter(name => /pivot/.test(name))) {
      expect(XMLValidator.validate(parts[path]), path).toBe(true);
    }
  });
});

describe('reading pivot tables', () => {
  it('reads each definition back with its area', () => {
    const sheet = parseExcel(
      withPivots([
        pivotTable(base),
        pivotTable({
          ...base,
          name: 'Wide',
          target: 'E3',
          columns: ['Year'],
          filters: ['Product'],
          values: [{ field: 'Sales', summarize: 'average', name: 'Mean', numberFormat: '0.0' }],
          style: 'PivotStyleDark2',
          showGrandTotals: false,
        }),
      ])
    ).sheets[1];

    expect(sheet.pivotTables).toEqual([
      { ...pivotTable(base).pivotTable, range: 'A1:B4' },
      {
        name: 'Wide',
        source: "'Data'!A1:D6",
        target: 'E3',
        rows: ['Region'],
        columns: ['Year'],
        values: [{ field: 'Sales', summarize: 'average', name: 'Mean', numberFormat: '0.0' }],
        filters: ['Product'],
        style: 'PivotStyleDark2',
        showGrandTotals: false,
        range: 'E3:G8',
      },
    ]);
    expect(parseExcelWithOptions(withPivots([pivotTable(base)])).sheets[1]).not.toHaveProperty(
      'pivotTables'
    );
  });

  const pivotRel = (target = '../pivotTables/pivotTable1.xml') =>
    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="${target}"/></Relationships>`;
  const cacheRel = `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`;
  const cacheXml = (source: string) =>
    `<pivotCacheDefinition xmlns="${SPREADSHEET_NS}"><cacheSource type="worksheet">${source}</cacheSource><cacheFields count="3"><cacheField name="Region"/><cacheField name="Line_x000a_two"/><cacheField name="Sales"/></cacheFields></pivotCacheDefinition>`;
  const foreign = (
    table: string,
    source = '<worksheetSource ref="A1:C9" sheet="Raw"/>',
    extra: Record<string, string> = {}
  ) =>
    buildXlsx(
      '<sheetData/>',
      Object.fromEntries(
        Object.entries({
          'xl/worksheets/_rels/sheet1.xml.rels': pivotRel(),
          'xl/pivotTables/_rels/pivotTable1.xml.rels': cacheRel,
          'xl/pivotTables/pivotTable1.xml': table,
          'xl/pivotCache/pivotCacheDefinition1.xml': cacheXml(source),
          ...extra,
        }).map(([path, xml]) => [path, strToU8(xml)])
      ),
      {
        styles: `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts count="1"><numFmt numFmtId="170" formatCode="0.000"/></numFmts></styleSheet>`,
      }
    );

  it('reads pivot tables written by Excel, with page fields, values on rows and built-in formats', () => {
    const sheet = parseExcel(
      foreign(
        `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="PivotTable1" cacheId="5" dataOnRows="1" rowGrandTotals="0"><location ref="B5:D9" firstHeaderRow="1" firstDataRow="1" firstDataCol="1" rowPageCount="2" colPageCount="1"/><rowFields count="2"><field x="-2"/><field x="0"/></rowFields><pageFields count="1"><pageField fld="1"/></pageFields><dataFields count="2"><dataField fld="2" subtotal="median" numFmtId="3"/><dataField name="Avg_x0020_sales" fld="2" subtotal="average" numFmtId="170"/></dataFields><pivotTableStyleInfo name="MyStyle"/></pivotTableDefinition>`
      )
    ).sheets[0];

    expect(sheet.pivotTables).toEqual([
      {
        name: 'PivotTable1',
        source: "'Raw'!A1:C9",
        target: 'B3',
        rows: ['Region'],
        columns: [],
        values: [
          { field: 'Sales', summarize: 'sum', name: 'Sum of Sales', numberFormat: '#,##0' },
          { field: 'Sales', summarize: 'average', name: 'Avg sales', numberFormat: '0.000' },
        ],
        filters: ['Line\ntwo'],
        range: 'B3:D9',
      },
    ]);
  });

  it('reads a source given by name', () => {
    const sheet = parseExcel(
      foreign(
        `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="P"><location ref="A1:B2"/><rowFields><field x="0"/></rowFields><dataFields><dataField fld="2"/></dataFields></pivotTableDefinition>`,
        '<worksheetSource name="Sales_x0020_table"/>'
      )
    ).sheets[0];

    expect(sheet.pivotTables?.[0]).toMatchObject({ source: 'Sales table', target: 'A1' });
  });

  it.each([
    ['no name', '<location ref="A1:B2"/>', undefined],
    ['no location', '', undefined],
    ['a bad location', '<location ref="nope"/>', undefined],
    ['an unknown field', '<location ref="A1:B2"/><rowFields><field x="7"/></rowFields>', undefined],
    ['an external source', '<location ref="A1:B2"/>', '<consolidation/>'],
    ['a worksheet source without a range', '<location ref="A1:B2"/>', '<worksheetSource/>'],
  ])('skips a pivot table with %s', (label, body, source) => {
    const name = label === 'no name' ? '' : ' name="P"';
    const sheet = parseExcel(
      foreign(
        `<pivotTableDefinition xmlns="${SPREADSHEET_NS}"${name}>${body}</pivotTableDefinition>`,
        source
      )
    ).sheets[0];

    expect(sheet).not.toHaveProperty('pivotTables');
  });

  it('skips a pivot table whose cache is missing or of another type', () => {
    const table = `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="P"><location ref="A1:B2"/></pivotTableDefinition>`;

    for (const extra of [
      { 'xl/pivotTables/_rels/pivotTable1.xml.rels': `<Relationships xmlns="${REL_NS}"/>` },
      { 'xl/pivotCache/pivotCacheDefinition1.xml': '<broken' },
      {
        'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition xmlns="${SPREADSHEET_NS}"><cacheSource type="external"><worksheetSource ref="A1:B2" sheet="S"/></cacheSource></pivotCacheDefinition>`,
      },
    ]) {
      expect(parseExcel(foreign(table, undefined, extra)).sheets[0]).not.toHaveProperty(
        'pivotTables'
      );
    }
  });
});

describe('pivot tables in a Workbook', () => {
  const source = () =>
    write([
      { data: sales(), options: { name: 'Data' } },
      {
        data: [['Note above'], []],
        pivotTables: [
          pivotTable({
            ...base,
            target: 'A3',
            filters: ['Year'],
            values: [{ field: 'Sales', numberFormat: '0.00' }],
          }),
          pivotTable({ ...base, name: 'Side', target: 'E3', columns: ['Product'] }),
        ],
        options: { name: 'Report' },
      },
    ]);

  it('keeps pivot tables through a round trip and renders them again', () => {
    const original = source();
    const workbook = Workbook.fromBuffer(original, ALL_PARTS);
    const again = workbook.toBuffer();

    expect(parseExcel(again).sheets[1].pivotTables).toEqual(
      parseExcel(original).sheets[1].pivotTables
    );
    expect(grid(parseExcel(again).sheets[1])).toEqual(grid(parseExcel(original).sheets[1]));
    expect(workbook.getCellValue('Report', 4, 0)).toBeNull();
    expect(workbook.getCellValue('Report', 0, 0)).toBe('Note above');
    expect(workbook.getCellStyle('Report', 6, 1)).toBeUndefined();
    expect(files(again)['xl/pivotTables/pivotTable2.xml']).toBe(
      files(original)['xl/pivotTables/pivotTable2.xml']
    );
  });

  it('renders new values after the source data changes', () => {
    const workbook = Workbook.fromBuffer(source(), ALL_PARTS);
    workbook.setCellValue('Data', 1, 3, 1000);

    expect(parseExcel(workbook.toBuffer()).sheets[1].data[6][1].value).toBe(1030);
  });

  it('adds, lists and removes pivot tables', () => {
    const workbook = Workbook.create(ALL_PARTS);
    workbook.addSheet('Data', sales());
    workbook.addSheet('Report');
    workbook.addPivotTable('Report', base);

    expect(() => workbook.addPivotTable('Report', { ...base, name: 'TOTALS' })).toThrow(
      'Sheet "Report" already has a pivot table named "TOTALS"'
    );
    expect(() => workbook.addPivotTable('Report', { ...base, rows: [] })).toThrow(
      'must be a non-empty array'
    );
    const [listed] = workbook.getPivotTables('Report');
    listed.rows.push('Year');
    listed.values[0].name = 'Changed';
    expect(workbook.getPivotTables('Report')).toEqual([pivotTable(base).pivotTable]);
    expect(parseExcel(workbook.toBuffer()).sheets[1].pivotTables).toHaveLength(1);

    workbook.removePivotTable('Report', 'totals');
    expect(workbook.getPivotTables('Report')).toEqual([]);
  });

  it('follows renamed and removed source sheets', () => {
    const workbook = Workbook.fromBuffer(source(), ALL_PARTS);
    workbook.renameSheet('Data', "Sales '24");

    expect(workbook.getPivotTables('Report').map(entry => entry.source)).toEqual([
      "'Sales ''24'!A1:D6",
      "'Sales ''24'!A1:D6",
    ]);
    expect(parseExcel(workbook.toBuffer()).sheets[1].pivotTables).toHaveLength(2);

    workbook.renameSheet('Report', 'Summary');
    expect(workbook.getPivotTables('Summary')[0].source).toBe("'Sales ''24'!A1:D6");

    workbook.removeSheet("Sales '24");
    expect(workbook.getPivotTables('Summary')).toEqual([]);
  });

  it('moves sources and targets when rows and columns are inserted or deleted', () => {
    const workbook = Workbook.fromBuffer(source(), ALL_PARTS);
    workbook.insertRows('Data', 3, 2);
    workbook.insertRows('Report', 0, 1);
    workbook.insertColumns('Report', 0, 1);

    expect(workbook.getPivotTables('Report').map(entry => [entry.source, entry.target])).toEqual([
      ["'Data'!A1:D8", 'B4'],
      ["'Data'!A1:D8", 'F4'],
    ]);

    workbook.deleteRows('Data', 0, 8);
    expect(workbook.getPivotTables('Report')).toEqual([]);

    const other = Workbook.fromBuffer(source(), ALL_PARTS);
    other.deleteColumns('Report', 4, 1);
    expect(other.getPivotTables('Report').map(entry => entry.name)).toEqual(['Totals']);
  });

  it('drops a loaded pivot table it cannot render and keeps its cells', () => {
    const original = source();
    const unzipped = unzipSync(original);
    unzipped['xl/pivotCache/pivotCacheDefinition1.xml'] = strToU8(
      strFromU8(unzipped['xl/pivotCache/pivotCacheDefinition1.xml']).replace(
        'sheet="Data"',
        'sheet="Gone"'
      )
    );
    unzipped['xl/pivotTables/pivotTable2.xml'] = strToU8(
      strFromU8(unzipped['xl/pivotTables/pivotTable2.xml']).replace('ref="E3:H7"', 'ref="A1:B2"')
    );
    const workbook = Workbook.fromBuffer(zipSync(unzipped), ALL_PARTS);

    expect(workbook.getPivotTables('Report')).toEqual([]);
    expect(workbook.getCellValue('Report', 2, 0)).toBe('Year');
    expect(workbook.getCellValue('Report', 4, 0)).toBe('Row Labels');
    expect(workbook.getCellValue('Report', 2, 4)).toBe('Sum of Sales');
  });
});
