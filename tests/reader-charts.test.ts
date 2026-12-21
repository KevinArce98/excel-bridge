import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { strToU8 } from 'fflate';
import { ExcelReader, ExcelWriter, chart, readCharts, readImages } from '../src';
import type { ChartOptions, ParsedChart, ReadChartsPart } from '../src';
import { REL_NS, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';

const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

const SALES = [
  ['Month', 'North', 'South', 'Margin'],
  ['Jan', 120, 80, 0.21],
  ['Feb', 150, 95, 0.24],
  ['Mar', 170, 110, 0.19],
];

const readWithCharts = (bytes: Uint8Array) =>
  new ExcelReader({ charts: readCharts() }).parseFromBuffer(bytes);

const roundTrip = (options: ChartOptions, range = 'F2:M18'): ParsedChart =>
  readWithCharts(
    new ExcelWriter().createWorkbookBuffer([
      { data: SALES, options: { name: 'Data' }, charts: [chart(range, options)] },
    ])
  ).sheets[0].charts?.[0] as ParsedChart;

const withoutPlacement = ({
  range: _range,
  from: _from,
  to: _to,
  name: _name,
  width: _width,
  height: _height,
  ...rest
}: ParsedChart) => rest;

const north = {
  name: { formula: 'Data!$B$1' },
  values: 'Data!$B$2:$B$4',
  categories: 'Data!$A$2:$A$4',
};
const south = { name: 'South', values: 'Data!$C$2:$C$4', categories: 'Data!$A$2:$A$4' };

const relationships = (entries: Array<[string, string, string, string?]>) =>
  strToU8(
    `<?xml version="1.0"?><Relationships xmlns="${REL_NS}">${entries
      .map(
        ([id, type, target, mode]) =>
          `<Relationship Id="${id}" Type="${OFFICE_REL_NS}/${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`
      )
      .join('')}</Relationships>`
  );

const marker = (tag: string, col: number, row: number) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

const frame = (id: number, relationshipId: string) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart xmlns:c="${CHART_NS}" r:id="${relationshipId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;

const twoCell = (id: number, relationshipId: string, col = 1, row = 1) =>
  `<xdr:twoCellAnchor>${marker('from', col, row)}${marker('to', col + 5, row + 10)}${frame(id, relationshipId)}<xdr:clientData/></xdr:twoCellAnchor>`;

const chartSpace = (plotArea: string, chartBody = '') =>
  `<?xml version="1.0"?><c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${DRAWINGML_NS}"><c:chart>${chartBody}<c:plotArea><c:layout/>${plotArea}</c:plotArea></c:chart></c:chartSpace>`;

const series = (index: number, inner: string) =>
  `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${inner}</c:ser>`;

const ref = (kind: 'numRef' | 'strRef', formula: string) =>
  `<c:${kind}><c:f>${formula}</c:f></c:${kind}>`;

const foreignBook = (anchors: string, charts: Record<string, string>, drawingRels?: Uint8Array) =>
  buildXlsx('<sheetData/><drawing r:id="rId1"/>', {
    'xl/worksheets/_rels/sheet1.xml.rels': relationships([
      ['rId1', 'drawing', '../drawings/drawing1.xml'],
    ]),
    'xl/drawings/drawing1.xml': strToU8(
      `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="${DRAWING_NS}" xmlns:a="${DRAWINGML_NS}" xmlns:r="${OFFICE_REL_NS}">${anchors}</xdr:wsDr>`
    ),
    'xl/drawings/_rels/drawing1.xml.rels':
      drawingRels ??
      relationships(
        Object.keys(charts).map((path, index) => [`rId${index + 1}`, 'chart', `../charts/${path}`])
      ),
    ...Object.fromEntries(
      Object.entries(charts).map(([path, xml]) => [`xl/charts/${path}`, strToU8(xml)])
    ),
  });

const readForeign = (plotArea: string, chartBody = '') =>
  readWithCharts(foreignBook(twoCell(2, 'rId1'), { 'chart1.xml': chartSpace(plotArea, chartBody) }))
    .sheets[0].charts?.[0];

describe('readCharts()', () => {
  const kinds: Array<[string, ChartOptions]> = [
    ['column', { type: 'column', series: [north, south], title: 'Sales', legend: 'right' }],
    [
      'stacked column',
      {
        type: 'column',
        series: [north, { ...south, color: '#ED7D31' }],
        stacked: true,
        gapWidth: 60,
        dataLabels: { value: true },
      },
    ],
    ['bar', { type: 'bar', series: [north], stacked: 'percent', legend: false }],
    [
      'line',
      {
        type: 'line',
        series: [north, south],
        markers: true,
        smooth: true,
        yAxis: { min: 0, max: 200, title: 'Units', numberFormat: '#,##0', gridlines: false },
      },
    ],
    ['plain line', { type: 'line', series: [north], xAxis: { title: 'Month', gridlines: true } }],
    ['area', { type: 'area', series: [north, south], stacked: true, legend: 'top' }],
    [
      'pie',
      {
        type: 'pie',
        series: [north],
        colors: ['#4472C4', '#ED7D31', '#A5A5A5'],
        dataLabels: { percent: true, category: true },
      },
    ],
    [
      'doughnut',
      {
        type: 'doughnut',
        series: [north, { ...south, color: '#00FF00' }],
        holeSize: 70,
        legend: 'left',
      },
    ],
    [
      'scatter',
      {
        type: 'scatter',
        series: [{ values: 'Data!$C$2:$C$4', categories: 'Data!$B$2:$B$4' }],
        xAxis: { min: 0, max: 200 },
      },
    ],
    [
      'scatter lines',
      {
        type: 'scatter',
        series: [{ name: 'S', values: 'Data!$C$2:$C$4', color: '#123456' }],
        lines: true,
        markers: false,
        smooth: true,
      },
    ],
    [
      'combo',
      {
        type: 'column',
        series: [
          north,
          { ...south, type: 'line', secondaryAxis: true },
          { values: 'Data!$D$2:$D$4', type: 'area' },
        ],
        markers: true,
        secondaryYAxis: { title: 'Margin', numberFormat: '0%' },
      },
    ],
    [
      'secondary bars',
      {
        type: 'bar',
        series: [north, { ...south, secondaryAxis: true }],
        dataLabels: { seriesName: true },
      },
    ],
  ];

  it.each(kinds)('reads back a %s chart as chart() takes it', (_label, options) => {
    const parsed = roundTrip(options);
    expect(withoutPlacement(parsed)).toEqual({
      ...options,
      series: options.series?.map(entry =>
        typeof entry.name === 'object'
          ? { ...entry, name: { ...entry.name, result: 'North' } }
          : entry
      ),
    });
  });

  it('reads where a chart is anchored', () => {
    const parsed = roundTrip({ type: 'column', series: [north] });
    expect(parsed).toMatchObject({
      range: 'F2:M18',
      from: { col: 5, row: 1, colOffset: 0, rowOffset: 0 },
      to: { col: 13, row: 18, colOffset: 0, rowOffset: 0 },
      name: 'Chart 1',
    });
    expect(
      roundTrip(
        {
          type: 'line',
          series: [north],
          width: 300,
          height: 200,
          name: 'Small',
          description: 'A chart',
        },
        'B2'
      )
    ).toMatchObject({
      range: 'B2',
      width: 300,
      height: 200,
      name: 'Small',
      description: 'A chart',
    });
  });

  it('leaves charts out unless asked and keeps them apart from images', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      {
        data: SALES,
        options: { name: 'Data' },
        charts: [chart('F2', { type: 'pie', series: [north] })],
      },
      { data: [[1]] },
    ]);
    expect(new ExcelReader().parseFromBuffer(bytes).sheets[0].charts).toBeUndefined();
    const both = new ExcelReader({ images: readImages(), charts: readCharts() }).parseFromBuffer(
      bytes
    );
    expect(both.sheets[0].images).toBeUndefined();
    expect(both.sheets[0].charts).toHaveLength(1);
    expect(both.sheets[1].charts).toBeUndefined();
  });

  it('reads the charts of a hucre file', () => {
    const parsed = readWithCharts(readFileSync('tests/fixtures/hucre-chart-template.xlsx'));
    expect(parsed.sheets[0].charts?.map(entry => [entry.type, entry.range])).toEqual([
      ['column', 'A6:F20'],
      ['line', 'D1:H3'],
    ]);
    expect(parsed.sheets[0].charts?.[0]).toMatchObject({
      title: 'Revenue',
      legend: 'right',
      series: [{ name: 'Revenue', values: 'Sales!B2:B2', categories: 'Sales!A2:A2' }],
      yAxis: { gridlines: false },
    });
  });

  it('rejects an option not made with readCharts()', () => {
    expect(() => new ExcelReader({ charts: {} as ReadChartsPart })).toThrow(
      'Create charts with readCharts() from excel-bridge'
    );
  });

  describe('foreign charts', () => {
    const bar = (inner: string, extra = '') =>
      `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${inner}${extra}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:majorGridlines/><c:crossAx val="1"/><c:crossBetween val="between"/></c:valAx>`;

    it('returns unknown for chart kinds it does not model', () => {
      for (const kind of ['radarChart', 'bar3DChart', 'bubbleChart', 'stockChart', 'ofPieChart']) {
        expect(
          readForeign(
            `<c:${kind}>${series(0, `<c:val>${ref('numRef', 'S!$A$1:$A$2')}</c:val>`)}</c:${kind}>`
          )
        ).toEqual({
          type: 'unknown',
          range: 'B2:F11',
          from: { col: 1, row: 1, colOffset: 0, rowOffset: 0 },
          to: { col: 6, row: 11, colOffset: 0, rowOffset: 0 },
          name: 'Chart 2',
        });
      }
    });

    it('returns unknown for mixes, literal data, empty plots and broken XML', () => {
      const values = `<c:val>${ref('numRef', 'S!$A$1:$A$2')}</c:val>`;
      expect(
        readForeign(
          `<c:pieChart>${series(0, values)}</c:pieChart><c:lineChart>${series(1, values)}</c:lineChart>`
        )?.type
      ).toBe('unknown');
      expect(
        readForeign(
          `<c:barChart><c:barDir val="bar"/>${series(0, values)}</c:barChart><c:lineChart>${series(1, values)}</c:lineChart>`
        )?.type
      ).toBe('unknown');
      expect(
        readForeign(bar(series(0, '<c:val><c:numLit><c:ptCount val="1"/></c:numLit></c:val>')))
          ?.type
      ).toBe('unknown');
      expect(readForeign(bar(series(0, `<c:cat><c:strLit/></c:cat>${values}`)))?.type).toBe(
        'unknown'
      );
      expect(
        readForeign(bar(series(0, `<c:tx><c:strRef><c:f/></c:strRef></c:tx>${values}`)))?.type
      ).toBe('unknown');
      expect(readForeign(bar(series(0, `<c:tx/>${values}`)))?.type).toBe('column');
      expect(readForeign(bar(series(0, `<c:tx><c:rich/></c:tx>${values}`)))?.type).toBe('unknown');
      expect(readForeign('')?.type).toBe('unknown');
      expect(
        readWithCharts(foreignBook(twoCell(2, 'rId1'), { 'chart1.xml': '<c:chartSpace><c:chart>' }))
          .sheets[0].charts?.[0].type
      ).toBe('unknown');
      expect(
        readWithCharts(
          foreignBook(twoCell(2, 'rId1'), {
            'chart1.xml': `<c:chartSpace xmlns:c="${CHART_NS}"><c:chart><c:plotArea>x</c:plotArea></c:chart></c:chartSpace>`,
          })
        ).sheets[0].charts?.[0].type
      ).toBe('unknown');
    });

    it('reads titles, legends, axes and labels written in other ways', () => {
      const values = `<c:val>${ref('numRef', "'My data'!$A$1:$A$2")}</c:val>`;
      expect(
        readForeign(
          bar(series(0, `<c:tx>${ref('strRef', 'S!$B$1')}</c:tx>${values}`)),
          '<c:title><c:overlay/></c:title><c:legend/>'
        )
      ).toMatchObject({
        type: 'column',
        title: 'Chart Title',
        legend: 'right',
        series: [{ name: { formula: 'S!$B$1' }, values: "'My data'!$A$1:$A$2" }],
      });
      expect(
        readForeign(
          bar(
            series(
              0,
              `<c:tx><c:strRef><c:f>S!$B$1</c:f><c:strCache><c:pt idx="0"><c:v>Only</c:v></c:pt></c:strCache></c:strRef></c:tx>${values}`
            )
          ),
          '<c:title/><c:legend><c:legendPos val="constructor"/></c:legend>'
        )
      ).toMatchObject({ title: 'Only', legend: 'right' });
      expect(
        readForeign(bar(series(0, `<c:tx><c:v>Lit</c:v></c:tx>${values}`)), '<c:title/>')?.title
      ).toBe('Lit');
      expect(
        readForeign(
          bar(series(0, values)),
          `<c:title><c:tx><c:strRef><c:f>S!$A$1</c:f><c:strCache><c:pt idx="0"><c:v>From a cell</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title>`
        )?.title
      ).toBe('From a cell');
      const axes = `<c:barChart><c:barDir val="col"/>${series(0, values)}<c:dLbls><c:delete val="1"/></c:dLbls><c:axId val="1"/><c:axId val="2"/></c:barChart><c:valAx><c:axId val="2"/><c:scaling><c:min val="x"/><c:max val=""/></c:scaling><c:numFmt formatCode="0.0" sourceLinked="0"/><c:crossAx val="1"/></c:valAx><c:dateAx><c:axId val="1"/><c:title/><c:numFmt formatCode="General"/></c:dateAx>`;
      expect(readForeign(axes)).toMatchObject({
        type: 'column',
        xAxis: { title: 'Axis Title' },
        yAxis: { numberFormat: '0.0', gridlines: false },
      });
      expect(readForeign(axes)).not.toHaveProperty('dataLabels');
      expect(
        readForeign(
          `<c:scatterChart><c:scatterStyle val="marker"/>${series(0, `<c:yVal>${ref('numRef', 'S!$A$1:$A$2')}</c:yVal>`)}<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/><c:axPos val="l"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:axPos val="b"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>`
        )
      ).toMatchObject({
        type: 'scatter',
        xAxis: { gridlines: true },
        yAxis: { gridlines: false },
      });
      expect(
        readForeign(
          `<c:lineChart>${series(0, `<c:marker><c:symbol val="none"/></c:marker>${values}<c:smooth/>`)}<c:marker val="0"/></c:lineChart>`
        )
      ).toEqual(expect.objectContaining({ type: 'line', smooth: true }));
      expect(
        readForeign(`<c:lineChart>${series(0, values)}<c:marker val="false"/></c:lineChart>`)
      ).not.toHaveProperty('markers');
    });

    it('reads pie slice colours only when every slice has one', () => {
      const pie = (points: string) =>
        readForeign(
          `<c:pieChart>${series(0, `${points}<c:val>${ref('numRef', 'S!$A$1:$A$2')}</c:val>`)}</c:pieChart>`
        );
      const point = (index: number, color = 'FF0000') =>
        `<c:dPt><c:idx val="${index}"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr></c:dPt>`;
      expect(pie(point(0) + point(1, '00ff00'))?.colors).toEqual(['#FF0000', '#00FF00']);
      expect(pie(point(1))).not.toHaveProperty('colors');
      expect(pie(point(0, 'red'))).not.toHaveProperty('colors');
      expect(pie('<c:dPt><c:spPr/></c:dPt>')).not.toHaveProperty('colors');
    });

    it('skips charts it cannot place and ignores other drawing content', () => {
      const anchors =
        twoCell(3, 'rId1', 2, 2) +
        `<xdr:oneCellAnchor>${marker('from', 0, 0)}<xdr:ext cx="952500" cy="0"/>${frame(2, 'rId2')}<xdr:clientData/></xdr:oneCellAnchor>` +
        `<xdr:twoCellAnchor>${marker('from', 0, 0)}${frame(4, 'rId1')}<xdr:clientData/></xdr:twoCellAnchor>` +
        `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/>${frame(5, 'rId1')}<xdr:clientData/></xdr:absoluteAnchor>` +
        `<xdr:twoCellAnchor>${marker('from', 0, 0)}${marker('to', 1, 1)}<xdr:graphicFrame><a:graphic><a:graphicData><c:chart xmlns:c="${CHART_NS}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>` +
        twoCell(6, 'rId3') +
        twoCell(7, 'rId4');
      const rels = relationships([
        ['rId1', 'chart', '../charts/chart1.xml'],
        ['rId2', 'chart', '../charts/chart2.xml'],
        ['rId3', 'chart', 'https://example.com/chart.xml', 'External'],
        ['rId4', 'chart', '../charts/missing.xml'],
      ]);
      const bar = chartSpace(
        `<c:barChart>${series(0, `<c:val>${ref('numRef', 'S!$A$1:$A$2')}</c:val>`)}</c:barChart>`
      );
      const charts = readWithCharts(
        foreignBook(anchors, { 'chart1.xml': bar, 'chart2.xml': bar }, rels)
      ).sheets[0].charts;
      expect(charts?.map(entry => [entry.range, entry.name, entry.width, entry.height])).toEqual([
        ['A1', 'Chart 2', undefined, undefined],
        ['C3:G12', 'Chart 3', undefined, undefined],
      ]);
    });

    it('reads nothing from sheets without drawings or without charts', () => {
      expect(readWithCharts(buildXlsx('<sheetData/>')).sheets[0].charts).toBeUndefined();
      expect(readWithCharts(foreignBook('', {})).sheets[0].charts).toBeUndefined();
      const bytes = buildXlsx('<sheetData/>', {
        'xl/worksheets/_rels/sheet1.xml.rels': relationships([
          ['rId1', 'drawing', '../drawings/none.xml'],
        ]),
      });
      expect(readWithCharts(bytes).sheets[0].charts).toBeUndefined();
      expect(SPREADSHEET_NS).toContain('spreadsheetml');
    });
  });
});
