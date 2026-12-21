import { describe, expect, it } from 'vitest';
import { ALL_PARTS } from './helpers/workbook-parts';
import {
  ExcelWriter,
  Workbook,
  chart,
  dataBar,
  image,
  parseExcel,
  pivotTable,
  readFormatExtensions,
  threadedComment,
} from '../src';
import { fixture } from './helpers/read';
import { editPackage, expectWellFormedPackage, replaceIn, text } from './helpers/package-parts';
import type { Files } from './helpers/package-parts';

const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 2,
  0, 0, 0, 2, 8, 2, 0, 0, 0,
]);

const SALES = [
  ['Region', 'Q1', 'Q2'],
  ['North', 10, 20],
  ['South', 30, 40],
  ['East', 50, 60],
];

const OTHER_PREFIX_RULES =
  '<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:y="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><y:conditionalFormattings><y:conditionalFormatting><y:cfRule type="expression" priority="9" id="{00000000-0000-0000-0000-00000000000F}"><xm:f>A1&gt;1</xm:f></y:cfRule><xm:sqref>A1:A2</xm:sqref></y:conditionalFormatting></y:conditionalFormattings></ext>';

const partsLike = (files: Files, pattern: RegExp): string[] =>
  [...files.keys()].filter(path => pattern.test(path)).sort();

const roundTrip = (bytes: Uint8Array, edit?: (workbook: Workbook) => void): Files => {
  const workbook = Workbook.fromBuffer(bytes, ALL_PARTS);
  edit?.(workbook);
  return expectWellFormedPackage(workbook.toBuffer());
};

const unmodeledPivot = (cacheId: string): Uint8Array =>
  editPackage(fixture('hucre-unmodeled.xlsx'), files => {
    replaceIn(files, 'xl/pivotTables/pivotTable1.xml', 'axis="axisRow"', 'axis="axisCol"');
    replaceIn(
      files,
      'xl/pivotTables/pivotTable1.xml',
      '<rowFields count="1"><field x="0"/></rowFields><rowItems count="1"><i><x/></i></rowItems>',
      '<rowItems count="1"><i/></rowItems><colFields count="1"><field x="0"/></colFields><colItems count="1"><i><x/></i></colItems>'
    );
    replaceIn(files, 'xl/pivotTables/pivotTable1.xml', 'cacheId="0"', `cacheId="${cacheId}"`);
    replaceIn(files, 'xl/workbook.xml', 'cacheId="0"', `cacheId="${cacheId}"`);
  });

const cacheTarget = (files: Files, cacheId: string): string => {
  const relationshipId = new RegExp(`<pivotCache cacheId="${cacheId}" r:id="([^"]+)"`).exec(
    text(files, 'xl/workbook.xml')
  )?.[1];
  const target = new RegExp(`Id="${relationshipId}"[^>]*Target="([^"]+)"`).exec(
    text(files, 'xl/_rels/workbook.xml.rels')
  )?.[1];
  return `xl/${target}`;
};

describe('pivot tables the model writes and the carry layer keeps', () => {
  const pivotBook = () =>
    new ExcelWriter().createWorkbookBuffer([
      { data: SALES, options: { name: 'Data' } },
      {
        data: [['Report']],
        pivotTables: [
          pivotTable({
            name: 'ByRegion',
            source: 'Data!A1:C4',
            target: 'A3',
            rows: ['Region'],
            values: [{ field: 'Q1' }],
          }),
          pivotTable({
            name: 'Second',
            source: 'Data!A1:C4',
            target: 'E3',
            rows: ['Region'],
            values: [{ field: 'Q2', summarize: 'max' }],
          }),
        ],
        options: { name: 'Report' },
      },
    ]);

  it('writes a pivot table the model rebuilds once, with one pivotCaches entry per cache', () => {
    const files = roundTrip(pivotBook(), workbook => workbook.insertRows('Data', 4));

    expect(partsLike(files, /^xl\/pivotTables\/[^/]+\.xml$/)).toHaveLength(2);
    expect(partsLike(files, /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/)).toHaveLength(2);
    expect(text(files, 'xl/workbook.xml').match(/<pivotCaches>/g)).toHaveLength(1);
    expect(text(files, 'xl/workbook.xml').match(/<pivotCache /g)).toHaveLength(2);
    expect(text(files, 'xl/worksheets/_rels/sheet2.xml.rels').match(/\/pivotTable"/g)).toHaveLength(
      2
    );
  });

  it('gives a kept pivot cache a new id when the writer uses its id', () => {
    const workbook = Workbook.fromBuffer(unmodeledPivot('1'), ALL_PARTS);
    workbook.addSheet('Report');
    workbook.addPivotTable('Report', {
      name: 'Totals',
      source: 'Data!A1:D4',
      target: 'A1',
      rows: ['Region'],
      values: [{ field: 'Q1' }],
    });
    const files = expectWellFormedPackage(workbook.toBuffer());
    const kept = partsLike(files, /^xl\/pivotTables\/[^/]+\.xml$/).find(path =>
      text(files, path).includes('name="SalesPivot"')
    ) as string;
    const keptId = /cacheId="(\d+)"/.exec(text(files, kept))?.[1] as string;

    expect(text(files, 'xl/workbook.xml').match(/<pivotCache cacheId="(\d+)"/g)).toEqual([
      '<pivotCache cacheId="1"',
      '<pivotCache cacheId="2"',
    ]);
    expect(keptId).toBe('2');
    expect(text(files, cacheTarget(files, keptId))).toContain('refreshedBy="hucre"');
    expect(text(files, cacheTarget(files, '1'))).not.toContain('refreshedBy="hucre"');
  });

  it('keeps a kept pivot cache id the writer does not use', () => {
    const workbook = Workbook.fromBuffer(unmodeledPivot('7'), ALL_PARTS);
    workbook.addSheet('Report');
    workbook.addPivotTable('Report', {
      name: 'Totals',
      source: 'Data!A1:D4',
      target: 'A1',
      rows: ['Region'],
      values: [{ field: 'Q1' }],
    });
    const files = expectWellFormedPackage(workbook.toBuffer());
    expect(text(files, 'xl/workbook.xml').match(/<pivotCache cacheId="(\d+)"/g)).toEqual([
      '<pivotCache cacheId="1"',
      '<pivotCache cacheId="7"',
    ]);
  });
});

describe('threaded comments the model writes', () => {
  it('writes one threaded comments part per sheet and one people part', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer(
      ['First', 'Second'].map(name => ({
        data: [['a', 'b']],
        threadedComments: [
          threadedComment('A1', {
            author: 'Ana',
            text: `On ${name}`,
            replies: [{ author: 'Ben', text: 'Seen' }],
          }),
        ],
        options: { name },
      }))
    );
    const files = roundTrip(bytes, workbook => workbook.insertRows('First', 0));

    expect(partsLike(files, /^xl\/threadedComments\//)).toEqual([
      'xl/threadedComments/threadedComment1.xml',
      'xl/threadedComments/threadedComment2.xml',
    ]);
    expect(partsLike(files, /^xl\/persons\//)).toEqual(['xl/persons/person.xml']);
    expect(text(files, 'xl/persons/person.xml').match(/<person /g)).toHaveLength(2);
    expect(text(files, 'xl/threadedComments/threadedComment1.xml')).toContain('ref="A2"');
  });
});

describe('drawings with charts', () => {
  it('models a drawing that holds only a chart and a picture', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      {
        data: SALES,
        charts: [chart('E2:J12', { type: 'column', data: 'A1:B4' })],
        images: [image(PNG, 'L2')],
        options: { name: 'Data' },
      },
    ]);
    const workbook = Workbook.fromBuffer(bytes, ALL_PARTS);
    workbook.insertRows('Data', 0);
    const files = expectWellFormedPackage(workbook.toBuffer());
    const drawing = text(files, 'xl/drawings/drawing1.xml');

    expect(partsLike(files, /^xl\/drawings\/[^/]+\.xml$/)).toEqual(['xl/drawings/drawing1.xml']);
    expect(partsLike(files, /^xl\/charts\/[^/]+\.xml$/)).toEqual(['xl/charts/chart1.xml']);
    expect(partsLike(files, /^xl\/media\//)).toEqual(['xl/media/image1.png']);
    expect(drawing.match(/<xdr:pic>/g)).toHaveLength(1);
    expect(drawing.match(/<xdr:graphicFrame/g)).toHaveLength(1);
    expect(text(files, 'xl/charts/chart1.xml')).toContain('Data!$B$3:$B$5');
  });

  it('keeps a drawing with a chart and a text box whole, and the model writes no pictures or charts', () => {
    const original = fixture('hucre-unmodeled.xlsx');
    const files = roundTrip(original, workbook => workbook.insertRows('Data', 10));

    expect(partsLike(files, /^xl\/drawings\/[^/]+\.xml$/)).toEqual(['xl/drawings/drawing1.xml']);
    expect(partsLike(files, /^xl\/charts\/[^/]+\.xml$/)).toEqual(['xl/charts/chart1.xml']);
    expect(partsLike(files, /^xl\/media\//)).toEqual(['xl/media/image1.png']);
    expect(text(files, 'xl/drawings/drawing1.xml')).toContain('TextBox 1');
    expect(text(files, 'xl/worksheets/_rels/sheet1.xml.rels').match(/\/drawing"/g)).toHaveLength(1);
  });

  it('renames a kept chart whose name the writer gives a chart it models', () => {
    const bytes = editPackage(
      new ExcelWriter().createWorkbookBuffer([
        {
          data: SALES,
          charts: [chart('E2:J12', { type: 'column', data: 'A1:B4' })],
          options: { name: 'Data' },
        },
        {
          data: [['Board']],
          charts: [chart('B2:H12', { type: 'line', series: [{ values: 'Data!$C$2:$C$4' }] })],
          options: { name: 'Board' },
        },
      ]),
      files =>
        replaceIn(
          files,
          'xl/drawings/drawing1.xml',
          '</xdr:wsDr>',
          '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9525" cy="9525"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="9" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>'
        )
    );
    const files = roundTrip(bytes);
    const keptDrawing = /Target="\.\.\/drawings\/(drawing\d+\.xml)"/.exec(
      text(files, 'xl/worksheets/_rels/sheet1.xml.rels')
    )?.[1];
    const keptChart = /Target="\.\.\/charts\/(chart\d+\.xml)"/.exec(
      text(files, `xl/drawings/_rels/${keptDrawing}.rels`)
    )?.[1];
    const modeledDrawing = /Target="\/?(?:xl\/)?(?:\.\.\/)?drawings\/(drawing\d+\.xml)"/.exec(
      text(files, 'xl/worksheets/_rels/sheet2.xml.rels')
    )?.[1];

    expect(partsLike(files, /^xl\/charts\/[^/]+\.xml$/)).toHaveLength(2);
    expect(keptDrawing).not.toBe(modeledDrawing);
    expect(text(files, `xl/drawings/${keptDrawing}`)).toContain('name="Box"');
    expect(text(files, `xl/charts/${keptChart}`)).toContain('<c:barChart>');
    expect(
      partsLike(files, /^xl\/charts\/[^/]+\.xml$/).filter(path =>
        text(files, path).includes('<c:lineChart>')
      )
    ).toHaveLength(1);
  });
});

describe('Excel 2010 rules the writer makes next to kept extensions', () => {
  it('writes one extension list with the data bar and the kept sparklines', () => {
    const workbook = Workbook.fromBuffer(fixture('hucre-unmodeled.xlsx'), ALL_PARTS);
    workbook.addConditionalFormat('Data', dataBar('B2:D4', { direction: 'rightToLeft' }));
    const bytes = workbook.toBuffer();
    const sheet = text(expectWellFormedPackage(bytes), 'xl/worksheets/sheet1.xml');
    const list = sheet.slice(sheet.lastIndexOf('<extLst>'));

    expect(sheet).toMatch(/<drawing r:id="rId\d+"\/>\s*<extLst><ext uri="\{78C0D931/);
    expect(list).toMatch(/^<extLst><ext uri="\{78C0D931[\s\S]*<\/ext><ext uri="\{05C60535/);
    expect(list.match(/<x14:sparkline>/g)).toHaveLength(3);
    expect(
      parseExcel(bytes, { formatExtensions: readFormatExtensions() }).sheets[0].conditionalFormats
    ).toEqual([{ type: 'dataBar', range: 'B2:D4', color: '#638EC6', direction: 'rightToLeft' }]);
  });

  it('keeps rules written in another prefix and declares the names they use', () => {
    const bytes = editPackage(
      new ExcelWriter().createWorkbookBuffer([
        {
          data: [[1], [2]],
          conditionalFormats: [dataBar('A1:A2', { direction: 'rightToLeft' })],
          options: { name: 'Data' },
        },
      ]),
      files =>
        replaceIn(
          files,
          'xl/worksheets/sheet1.xml',
          '</x14:conditionalFormattings></ext></extLst>',
          `</x14:conditionalFormattings></ext>${OTHER_PREFIX_RULES}</extLst>`
        )
    );
    const sheet = text(roundTrip(bytes), 'xl/worksheets/sheet1.xml');
    const list = sheet.slice(sheet.lastIndexOf('<extLst>'));

    expect(list.match(/<ext uri=/g)).toHaveLength(1);
    expect(list).toContain(
      '<y:conditionalFormatting xmlns:y="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><y:cfRule type="expression"'
    );
  });
});
