import { describe, expect, it } from 'vitest';
import { ALL_PARTS, MODEL_PARTS } from './helpers/workbook-parts';
import { Workbook, parseExcel } from '../src';
import { fixture } from './helpers/read';
import {
  editPackage,
  expectWellFormedPackage,
  openPackage,
  replaceIn,
  text,
} from './helpers/package-parts';
import type { Files } from './helpers/package-parts';

const source = () => fixture('hucre-unmodeled.xlsx');

const carriedPivot = (): Uint8Array =>
  editPackage(source(), files => {
    replaceIn(files, 'xl/pivotTables/pivotTable1.xml', 'axis="axisRow"', 'axis="axisCol"');
    replaceIn(
      files,
      'xl/pivotTables/pivotTable1.xml',
      '<rowFields count="1"><field x="0"/></rowFields><rowItems count="1"><i><x/></i></rowItems>',
      '<rowItems count="1"><i/></rowItems><colFields count="1"><field x="0"/></colFields><colItems count="1"><i><x/></i></colItems>'
    );
  });

const pivotParts = (files: Files): string[] =>
  [...files.keys()].filter(path => /^xl\/pivot(?:Tables|Cache)\/[^/]+\.xml$/.test(path)).sort();

const roundTrip = (bytes: Uint8Array, edit?: (workbook: Workbook) => void): Files => {
  const workbook = Workbook.fromBuffer(bytes, ALL_PARTS);
  edit?.(workbook);
  return expectWellFormedPackage(workbook.toBuffer());
};

const bytesOf = (files: Files, path: string): Uint8Array => files.get(path) as Uint8Array;

const formulas = (xml: string, name = 'c:f'): string[] =>
  [...xml.matchAll(new RegExp(`<${name}>([^<]*)</${name}>`, 'g'))].map(match => match[1]);

const markers = (xml: string): string[] =>
  [
    ...xml.matchAll(
      /<xdr:(from|to)><xdr:col>(\d+)<\/xdr:col><xdr:colOff>-?\d+<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/g
    ),
  ].map(match => `${match[1]}:${match[2]},${match[3]}`);

describe('a Workbook round trip keeps what it does not model', () => {
  const original = openPackage(source());

  it('writes the theme and the drawing with its chart and picture back unchanged', () => {
    const files = roundTrip(source());
    for (const path of [
      'xl/theme/theme1.xml',
      'xl/charts/chart1.xml',
      'xl/drawings/drawing1.xml',
      'xl/drawings/_rels/drawing1.xml.rels',
      'xl/media/image1.png',
    ]) {
      expect(bytesOf(files, path), path).toEqual(bytesOf(original, path));
    }
    expect(text(files, 'xl/_rels/workbook.xml.rels')).toContain('Target="theme/theme1.xml"');
  });

  it('writes the pivot table it rebuilds once, without the one it read', () => {
    const bytes = Workbook.fromBuffer(source(), ALL_PARTS).toBuffer();
    const files = expectWellFormedPackage(bytes);

    expect(pivotParts(files)).toEqual([
      'xl/pivotCache/pivotCacheDefinition1.xml',
      'xl/pivotCache/pivotCacheRecords1.xml',
      'xl/pivotTables/pivotTable1.xml',
    ]);
    expect(text(files, 'xl/workbook.xml').match(/<pivotCache /g)).toHaveLength(1);
    expect(text(files, 'xl/worksheets/_rels/sheet2.xml.rels').match(/pivotTable"/g)).toHaveLength(
      1
    );
    expect(Workbook.fromBuffer(bytes, ALL_PARTS).getPivotTables('Pivot')).toEqual(
      Workbook.fromBuffer(source(), ALL_PARTS).getPivotTables('Pivot')
    );
  });

  it('carries a pivot table it cannot rebuild, with its cache, unchanged', () => {
    const before = openPackage(carriedPivot());
    const workbook = Workbook.fromBuffer(carriedPivot(), ALL_PARTS);
    const files = expectWellFormedPackage(workbook.toBuffer());

    expect(workbook.getPivotTables('Pivot')).toEqual([]);
    for (const path of pivotParts(before)) {
      expect(bytesOf(files, path), path).toEqual(bytesOf(before, path));
    }
    expect(text(files, 'xl/workbook.xml')).toMatch(
      /<calcPr[^>]*\/>\s*<pivotCaches><pivotCache cacheId="0" r:id="rId\d+"\/><\/pivotCaches>\s*<\/workbook>/
    );
    expect(text(files, '[Content_Types].xml')).toContain(
      'PartName="/xl/pivotCache/pivotCacheRecords1.xml"'
    );
  });

  it('keeps the sparklines and points the sheet at the kept drawing instead of its pictures', () => {
    const files = roundTrip(source());
    const sheet = text(files, 'xl/worksheets/sheet1.xml');

    expect(sheet).toMatch(
      /<\/sheetData>[\s\S]*<drawing r:id="rId\d+"\/>\s*<extLst><ext uri="\{05C60535/
    );
    expect(formulas(sheet, 'xm:f')).toEqual(['Data!B2:D2', 'Data!B3:D3', 'Data!B4:D4']);
    expect([...files.keys()].filter(path => /^xl\/drawings\/drawing\d+\.xml$/.test(path))).toEqual([
      'xl/drawings/drawing1.xml',
    ]);
    expect(text(files, 'xl/worksheets/_rels/sheet2.xml.rels')).toContain(
      'Target="../pivotTables/pivotTable1.xml"'
    );
  });

  it('reads back the same data cells and renders the rebuilt pivot table', () => {
    const bytes = Workbook.fromBuffer(source(), ALL_PARTS).toBuffer();
    const [data, pivot] = parseExcel(bytes).sheets;
    expect(data.data.length).toBe(parseExcel(source()).sheets[0].data.length);
    expect(pivot.data.length).toBeGreaterThan(0);
    expect(Workbook.fromBuffer(bytes, ALL_PARTS).toBuffer().length).toBeGreaterThan(0);
  });

  it('moves charts, shapes, sparklines and the pivot source when rows are inserted', () => {
    const files = roundTrip(source(), workbook => workbook.insertRows('Data', 0, 2));
    const drawing = text(files, 'xl/drawings/drawing1.xml');

    expect(formulas(text(files, 'xl/charts/chart1.xml'))).toEqual(['Data!A4:A6', 'Data!B4:B6']);
    expect(markers(drawing)).toEqual([
      'from:1,24',
      'to:4,29',
      'from:8,3',
      'to:11,6',
      'from:1,8',
      'to:7,22',
    ]);
    expect(formulas(text(files, 'xl/worksheets/sheet1.xml'), 'xm:f')).toEqual([
      'Data!B4:D4',
      'Data!B5:D5',
      'Data!B6:D6',
    ]);
    expect(text(files, 'xl/worksheets/sheet1.xml')).toContain('<xm:sqref>E4</xm:sqref>');
    expect(text(files, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain(
      '<worksheetSource ref="A3:D6" sheet="Data"/>'
    );
  });

  it('shrinks ranges and drops the sparkline of a deleted row', () => {
    const files = roundTrip(source(), workbook => workbook.deleteRows('Data', 1));
    const sheet = text(files, 'xl/worksheets/sheet1.xml');

    expect(formulas(text(files, 'xl/charts/chart1.xml'))).toEqual(['Data!A2:A3', 'Data!B2:B3']);
    expect(formulas(sheet, 'xm:f')).toEqual(['Data!B2:D2', 'Data!B3:D3']);
    expect(sheet.match(/<x14:sparklineGroup\b/g)).toHaveLength(2);
    expect(text(files, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain(
      '<worksheetSource ref="A1:D3" sheet="Data"/>'
    );
    expect(markers(text(files, 'xl/drawings/drawing1.xml'))).toEqual([
      'from:1,21',
      'to:4,26',
      'from:8,1',
      'to:11,3',
      'from:1,5',
      'to:7,19',
    ]);
  });

  it('keeps the size of a chart set to move without resizing when rows inside it are deleted', () => {
    const files = roundTrip(source(), workbook => workbook.deleteRows('Data', 10, 2));
    expect(markers(text(files, 'xl/drawings/drawing1.xml'))).toEqual([
      'from:1,20',
      'to:4,25',
      'from:8,1',
      'to:11,4',
      'from:1,6',
      'to:7,20',
    ]);
  });

  it('moves objects when columns are inserted and grows the pivot source', () => {
    const files = roundTrip(carriedPivot(), workbook => workbook.insertColumns('Data', 2));

    expect(formulas(text(files, 'xl/charts/chart1.xml'))).toEqual(['Data!A2:A4', 'Data!B2:B4']);
    expect(text(files, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain(
      '<worksheetSource ref="A1:E4" sheet="Data"/>'
    );
    expect(markers(text(files, 'xl/drawings/drawing1.xml'))).toEqual([
      'from:1,22',
      'to:5,27',
      'from:9,1',
      'to:12,4',
      'from:1,6',
      'to:7,20',
    ]);
  });

  it('moves the pivot table with rows inserted above it', () => {
    const files = roundTrip(carriedPivot(), workbook => workbook.insertRows('Pivot', 0, 2));
    expect(text(files, 'xl/pivotTables/pivotTable1.xml')).toContain('<location ref="A5:B7"');
  });

  it.each([
    ['rows inserted inside it', (workbook: Workbook) => workbook.insertRows('Pivot', 3)],
    ['rows deleted from it', (workbook: Workbook) => workbook.deleteRows('Pivot', 4)],
    ['columns deleted from it', (workbook: Workbook) => workbook.deleteColumns('Pivot', 1)],
    ['its source sheet removed', (workbook: Workbook) => workbook.removeSheet('Data')],
    ['every source row deleted', (workbook: Workbook) => workbook.deleteRows('Data', 0, 4)],
    ['its sheet removed', (workbook: Workbook) => workbook.removeSheet('Pivot')],
  ])('drops the pivot table and its cache with %s', (_label, edit) => {
    const files = roundTrip(carriedPivot(), edit);
    expect([...files.keys()].some(path => path.startsWith('xl/pivot'))).toBe(false);
    expect(text(files, 'xl/workbook.xml')).not.toContain('pivotCache');
    expect(text(files, '[Content_Types].xml')).not.toContain('pivot');
  });

  it('follows a renamed source sheet', () => {
    const files = roundTrip(source(), workbook => workbook.renameSheet('Data', 'Sales Data'));

    expect(text(files, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain('sheet="Sales Data"');
    expect(formulas(text(files, 'xl/charts/chart1.xml'))).toEqual([
      "'Sales Data'!A2:A4",
      "'Sales Data'!B2:B4",
    ]);
    expect(formulas(text(files, 'xl/worksheets/sheet1.xml'), 'xm:f')[0]).toBe("'Sales Data'!B2:D2");
  });

  it('removes a chart whose data sheet is removed, with its part', () => {
    const bytes = editPackage(source(), files =>
      replaceIn(files, 'xl/charts/chart1.xml', /Data!/g, 'Pivot!')
    );
    const files = roundTrip(bytes, workbook => workbook.removeSheet('Pivot'));

    expect(files.has('xl/charts/chart1.xml')).toBe(false);
    expect(text(files, 'xl/drawings/drawing1.xml')).not.toContain('c:chart');
    expect(text(files, 'xl/drawings/drawing1.xml')).toContain('TextBox 1');
    expect(text(files, 'xl/drawings/_rels/drawing1.xml.rels')).not.toContain('chart');
  });

  it('removes a shape whose cells are all deleted', () => {
    const files = roundTrip(source(), workbook => workbook.deleteColumns('Data', 8, 3));
    const drawing = text(files, 'xl/drawings/drawing1.xml');
    expect(drawing).not.toContain('TextBox 1');
    expect(drawing).toContain('c:chart');
  });

  it('drops everything it does not model without workbookUnknownParts()', () => {
    const files = expectWellFormedPackage(Workbook.fromBuffer(source(), MODEL_PARTS).toBuffer());
    expect([...files.keys()].some(path => path.includes('theme'))).toBe(false);
    expect(text(files, 'xl/drawings/drawing1.xml')).not.toContain('TextBox 1');
    expect(text(files, 'xl/drawings/drawing1.xml')).toContain('c:chart');
    expect(text(files, 'xl/worksheets/sheet1.xml')).not.toContain('extLst');

    const unmodeled = expectWellFormedPackage(
      Workbook.fromBuffer(carriedPivot(), MODEL_PARTS).toBuffer()
    );
    expect(pivotParts(unmodeled)).toEqual([]);
  });

  it('declares the relationship prefix and puts the kept drawing before the notes', () => {
    const files = roundTrip(source(), workbook => workbook.setNote('Data', 'A1', 'Checked'));
    const sheet = text(files, 'xl/worksheets/sheet1.xml');

    expect(sheet).toMatch(
      /^[^>]*>\s*<worksheet [^>]*xmlns:r="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships"/
    );
    expect(sheet).toMatch(/<drawing r:id="rId\d+"\/>\s*<legacyDrawing r:id="rId\d+"\/>\s*<extLst>/);
  });

  it('grows the series and the charts it models over a duplicated row', () => {
    const files = roundTrip(fixture('hucre-chart-template.xlsx'), workbook =>
      workbook.duplicateRow('Sales', 1, 2)
    );

    expect(formulas(text(files, 'xl/charts/chart1.xml'))).toEqual([
      'Sales!$A$2:$A$4',
      'Sales!$B$2:$B$4',
    ]);
    expect(markers(text(files, 'xl/drawings/drawing1.xml'))).toEqual([
      'from:0,7',
      'to:6,22',
      'from:3,0',
      'to:8,5',
    ]);
  });

  it('keeps the parts when loading from a File', async () => {
    const workbook = await Workbook.fromFile(
      new File([source() as BlobPart], 'book.xlsx'),
      ALL_PARTS
    );
    expect(openPackage(workbook.toBuffer()).has('xl/charts/chart1.xml')).toBe(true);
  });
});

describe.each([
  'exceljs-report.xlsx',
  'exceljs-text.xlsx',
  'exceljs-template.xlsx',
  'sheetjs-report.xlsx',
  'sheetjs-values.xlsx',
  'hucre-report.xlsx',
  'hucre-chart-template.xlsx',
  'hucre-unmodeled.xlsx',
])('a round trip of %s', name => {
  it('writes a package whose parts all resolve, with the theme unchanged', () => {
    const original = openPackage(fixture(name));
    const files = roundTrip(fixture(name), workbook => {
      const [first] = workbook.getSheetNames();
      workbook.insertRows(first, 0);
      workbook.setCellValue(first, 0, 0, 'edited');
    });
    expect(bytesOf(files, 'xl/theme/theme1.xml')).toEqual(bytesOf(original, 'xl/theme/theme1.xml'));
    expect(files.has('xl/calcChain.xml')).toBe(false);
  });
});
