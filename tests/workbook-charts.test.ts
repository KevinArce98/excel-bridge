import { describe, expect, it } from 'vitest';
import { ALL_PARTS } from './helpers/workbook-parts';
import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import { ExcelReader, ExcelWriter, Workbook, chart, image, readCharts, readImages } from '../src';
import type { ChartOptions, ParsedChart } from '../src';

const PIXEL_PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/eL9GtQAAAABJRU5ErkJggg=='
  ),
  char => char.charCodeAt(0)
);

const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const STYLE_TYPE = 'http://schemas.microsoft.com/office/2011/relationships/chartStyle';
const COLORS_TYPE = 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const SALES = [
  ['Month', 'North', 'South'],
  ['Jan', 120, 80],
  ['Feb', 150, 95],
  ['Mar', 170, 110],
];

const north = {
  name: { formula: 'Data!$B$1' },
  values: 'Data!$B$2:$B$4',
  categories: 'Data!$A$2:$A$4',
};

const book = (charts: ChartOptions[], ranges = ['E2:J12', 'E14:J24']) =>
  new ExcelWriter().createWorkbookBuffer([
    {
      data: SALES,
      options: { name: 'Data' },
      charts: charts.map((options, index) => chart(ranges[index], options)),
      images: [image(PIXEL_PNG, 'L2')],
    },
    {
      data: [['Dashboard']],
      options: { name: 'Dashboard' },
      charts: [chart('B2:H12', { type: 'line', series: [north] })],
    },
  ]);

const chartsOf = (bytes: Uint8Array, sheet = 0): ParsedChart[] =>
  new ExcelReader({ charts: readCharts() }).parseFromBuffer(bytes).sheets[sheet].charts ?? [];

const files = (bytes: Uint8Array) => {
  const entries = unzipSync(bytes);
  return { entries, text: (path: string) => strFromU8(entries[path]) };
};

const expectValidPackage = (bytes: Uint8Array) => {
  const { entries, text } = files(bytes);
  const contentTypes = text('[Content_Types].xml');
  for (const path of Object.keys(entries)) {
    if (path === '[Content_Types].xml' || path.startsWith('xl/media/')) continue;
    expect(XMLValidator.validate(text(path)), path).toBe(true);
    const extension = path.slice(path.lastIndexOf('.') + 1);
    expect(
      contentTypes.includes(`PartName="/${path}"`) ||
        contentTypes.includes(`Extension="${extension}"`),
      path
    ).toBe(true);
  }
  for (const relsPath of Object.keys(entries).filter(name => name.endsWith('.rels'))) {
    const directory = relsPath.replace(/_rels\/[^/]+$/, '');
    for (const [, target, mode] of text(relsPath).matchAll(
      /Target="([^"]+)"(?: TargetMode="(\w+)")?/g
    )) {
      if (mode === 'External') continue;
      const resolved = target.startsWith('/')
        ? target.slice(1)
        : new URL(target, `file:///${directory}`).pathname.slice(1);
      expect(entries[resolved], `${relsPath} -> ${target}`).toBeDefined();
    }
  }
};

const radarXml = (formula = 'Data!$B$2:$B$4') =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${OFFICE_REL_NS}"><c:chart><c:plotArea><c:layout/><c:radarChart><c:radarStyle val="marker"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>${formula}</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:radarChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart><c:userShapes r:id="rId3"/></c:chartSpace>`;

const withRadar = (bytes: Uint8Array, xml = radarXml()): Uint8Array => {
  const entries = unzipSync(bytes);
  entries['xl/charts/chart2.xml'] = strToU8(xml);
  entries['xl/charts/_rels/chart2.xml.rels'] = strToU8(
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${STYLE_TYPE}" Target="style7.xml"/><Relationship Id="rId2" Type="${COLORS_TYPE}" Target="colors7.xml"/><Relationship Id="rId3" Type="${OFFICE_REL_NS}/chartUserShapes" Target="../drawings/drawing9.xml"/><Relationship Id="rId4" Type="${OFFICE_REL_NS}/hyperlink" Target="https://example.com" TargetMode="External"/><Relationship Id="rId5" Type="${OFFICE_REL_NS}/image" Target="../media/gone.png"/></Relationships>`
  );
  entries['xl/charts/style7.xml'] = strToU8(
    '<?xml version="1.0"?><cs:chartStyle xmlns:cs="cs" id="201"/>'
  );
  entries['xl/charts/colors7.xml'] = strToU8(
    '<?xml version="1.0"?><cs:colorStyle xmlns:cs="cs" id="10"/>'
  );
  entries['xl/drawings/drawing9.xml'] = strToU8(
    `<?xml version="1.0"?><c:userShapes xmlns:c="${CHART_NS}"/>`
  );
  entries['xl/drawings/_rels/drawing9.xml.rels'] = strToU8(
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/image" Target="../media/image5.png"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart2.xml"/></Relationships>`
  );
  entries['xl/media/image5.png'] = PIXEL_PNG;
  entries['[Content_Types].xml'] = strToU8(
    strFromU8(entries['[Content_Types].xml']).replace(
      '</Types>',
      '<Override PartName="/xl/charts/style7.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/><Override PartName="/xl/charts/colors7.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/><Override PartName="/xl/drawings/drawing9.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>'
    )
  );
  return zipSync(entries);
};

describe('Workbook keeps charts', () => {
  it('writes back the charts it models with chart()', () => {
    const options: ChartOptions[] = [
      {
        type: 'column',
        series: [north],
        title: 'Sales',
        stacked: true,
        dataLabels: { value: true },
      },
      {
        type: 'scatter',
        series: [{ values: 'Data!$C$2:$C$4', categories: 'Data!$B$2:$B$4' }],
        lines: true,
      },
    ];
    const bytes = book(options);
    const again = Workbook.fromBuffer(bytes, ALL_PARTS).toBuffer();
    expectValidPackage(again);
    expect(chartsOf(again)).toEqual(chartsOf(bytes));
    expect(chartsOf(again, 1)).toEqual(chartsOf(bytes, 1));
    expect(
      new ExcelReader({ images: readImages() }).parseFromBuffer(again).sheets[0].images
    ).toHaveLength(1);
    expect(files(again).text('xl/charts/chart1.xml')).toContain('<c:v>170</c:v>');
  });

  it('keeps the charts of a hucre file', () => {
    const bytes = readFileSync('tests/fixtures/hucre-chart-template.xlsx');
    const again = Workbook.fromBuffer(bytes, ALL_PARTS).toBuffer();
    expectValidPackage(again);
    expect(chartsOf(again).map(entry => [entry.type, entry.range])).toEqual([
      ['column', 'A6:F20'],
      ['line', 'D1:H3'],
    ]);
    expect(chartsOf(again)[0]).toMatchObject({
      title: 'Revenue',
      series: [{ name: 'Revenue', values: 'Sales!$B$2', categories: 'Sales!$A$2' }],
    });
  });

  it('keeps a chart it cannot model as it was, with its style, colour and shape parts', () => {
    const bytes = withRadar(
      book([
        { type: 'column', series: [north] },
        { type: 'line', series: [north] },
      ])
    );
    expect(chartsOf(bytes).map(entry => entry.type)).toEqual(['column', 'unknown']);
    const again = Workbook.fromBuffer(bytes, ALL_PARTS).toBuffer();
    expectValidPackage(again);
    const { entries, text } = files(again);
    expect(text('xl/charts/chart2.xml')).toBe(radarXml());
    const rels = text('xl/charts/_rels/chart2.xml.rels');
    expect(rels).toContain(`Type="${STYLE_TYPE}" Target="/xl/charts/style1.xml"`);
    expect(rels).toContain(`Type="${COLORS_TYPE}" Target="/xl/charts/colors1.xml"`);
    expect(rels).toContain('Target="/xl/drawings/drawing2.xml"');
    expect(rels).toContain('Target="https://example.com" TargetMode="External"');
    expect(rels).not.toContain('gone.png');
    expect(text('xl/charts/style1.xml')).toContain('id="201"');
    expect(text('xl/drawings/_rels/drawing2.xml.rels')).toContain('Target="/xl/media/image2.png"');
    expect(text('xl/drawings/_rels/drawing2.xml.rels')).toContain('Target="/xl/charts/chart2.xml"');
    expect(entries['xl/media/image1.png']).toEqual(PIXEL_PNG);
    expect(entries['xl/media/image2.png']).toEqual(PIXEL_PNG);
    expect(text('[Content_Types].xml')).toContain(
      '<Override PartName="/xl/charts/style1.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/>'
    );
    expect(text('[Content_Types].xml')).toContain(
      '<Override PartName="/xl/media/image2.png" ContentType="image/png"/>'
    );
    expect(chartsOf(again).map(entry => entry.type)).toEqual(['column', 'unknown']);
  });

  it('keeps a modelled chart that chart() cannot write as it was', () => {
    const bytes = withRadar(
      book([
        { type: 'column', series: [north] },
        { type: 'line', series: [north] },
      ]),
      radarXml()
        .replace(/radar/g, 'bar')
        .replace('<c:barStyle val="marker"/>', '<c:barDir val="col"/>')
        .replace('<c:f>Data!$B$2:$B$4</c:f>', '<c:f>(Data!$B$2,Data!$B$4)</c:f>')
    );
    expect(chartsOf(bytes)[1]).toMatchObject({
      type: 'column',
      series: [{ values: '(Data!$B$2,Data!$B$4)' }],
    });
    const { text } = files(Workbook.fromBuffer(bytes, ALL_PARTS).toBuffer());
    expect(text('xl/charts/chart2.xml')).toContain('<c:f>(Data!$B$2,Data!$B$4)</c:f>');
    expect(text('xl/charts/_rels/chart2.xml.rels')).toContain('/xl/charts/style1.xml');
  });

  it('moves and resizes charts with inserted and deleted rows and columns', () => {
    const workbook = Workbook.fromBuffer(
      book([
        { type: 'column', series: [north] },
        { type: 'pie', series: [north] },
      ]),
      ALL_PARTS
    );
    workbook.insertRows('Data', 2, 2);
    workbook.insertColumns('Data', 0, 1);
    const saved = workbook.toBuffer();
    const moved = chartsOf(saved);
    expect(moved.map(entry => entry.range)).toEqual(['F2:K14', 'F16:K26']);
    expect(moved[0]).toMatchObject({
      type: 'column',
      series: [
        {
          name: { formula: 'Data!$C$1', result: 'North' },
          values: 'Data!$C$2:$C$6',
          categories: 'Data!$B$2:$B$6',
        },
      ],
    });
    expect(chartsOf(saved, 1)[0]).toMatchObject({
      range: 'B2:H12',
      series: [{ values: 'Data!$C$2:$C$6' }],
    });
    expect(files(saved).text('xl/charts/chart1.xml')).toContain(
      '<c:ptCount val="5"/><c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="3"><c:v>150</c:v></c:pt><c:pt idx="4"><c:v>170</c:v></c:pt>'
    );
  });

  it('drops a chart whose cells are all deleted and shifts the formulas of a kept chart', () => {
    const bytes = withRadar(
      book([
        { type: 'column', series: [north] },
        { type: 'line', series: [north] },
      ])
    );
    const workbook = Workbook.fromBuffer(bytes, ALL_PARTS);
    workbook.deleteRows('Data', 13, 12);
    workbook.deleteRows('Data', 2, 1);
    const saved = workbook.toBuffer();
    expect(chartsOf(saved).map(entry => [entry.type, entry.range])).toEqual([['column', 'E2:J11']]);
    expect(chartsOf(saved)[0]).toMatchObject({ series: [{ values: 'Data!$B$2:$B$3' }] });

    const kept = Workbook.fromBuffer(bytes, ALL_PARTS);
    kept.deleteRows('Data', 1, 1);
    kept.duplicateRow('Data', 2, 2);
    const { text } = files(kept.toBuffer());
    expect(text('xl/charts/chart2.xml').match(/<c:f>[^<]*<\/c:f>/g)).toEqual([
      '<c:f>Data!$A$2:$A$5</c:f>',
      '<c:f>Data!$B$2:$B$5</c:f>',
    ]);
  });

  it('writes a chart whose data sheet was removed without its cache', () => {
    const workbook = Workbook.fromBuffer(book([{ type: 'column', series: [north] }]), ALL_PARTS);
    workbook.removeSheet('Data');
    const { text } = files(workbook.toBuffer());
    expect(text('xl/charts/chart1.xml')).toContain('<c:f>Data!$B$2:$B$4</c:f></c:numRef>');
  });

  it('keeps charts through a sheet rename and on a new sheet list', () => {
    const workbook = Workbook.fromBuffer(book([{ type: 'area', series: [north] }]), ALL_PARTS);
    workbook.renameSheet('Dashboard', 'Board');
    workbook.addSheet('Empty');
    const saved = workbook.toBuffer();
    expect(chartsOf(saved, 1)).toHaveLength(1);
    expect(chartsOf(saved, 2)).toEqual([]);
  });
});
