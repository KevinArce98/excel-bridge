import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  chart,
  createExcelWorkbookStream,
  image,
  note,
  streamToBuffer,
  table,
} from '../src';
import type { ChartOptions, ExcelData } from '../src';

const PIXEL_PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/eL9GtQAAAABJRU5ErkJggg=='
  ),
  char => char.charCodeAt(0)
);

const SALES = [
  ['Month', 'North', 'South', 'Margin'],
  ['Jan', 120, 80, 0.21],
  ['Feb', 150, 95, 0.24],
  ['Mar', 170, 110, 0.19],
];

const north = {
  name: { formula: 'Data!$B$1' },
  values: 'Data!$B$2:$B$4',
  categories: 'Data!$A$2:$A$4',
};
const south = { name: 'South', values: 'Data!C2:C4', categories: 'Data!A2:A4' };

const write = (sheets: ExcelData[]) => {
  const files = unzipSync(new ExcelWriter().createWorkbookBuffer(sheets));
  return {
    files,
    text: (path: string) => strFromU8(files[path]),
  };
};

const chartXml = (options: ChartOptions, extra: Partial<ExcelData> = {}) =>
  write([
    { data: SALES, options: { name: 'Data' }, charts: [chart('F2:M18', options)], ...extra },
  ]).text('xl/charts/chart1.xml');

const expectOrdered = (xml: string, markers: string[]) => {
  const positions = markers.map(marker => xml.indexOf(marker));
  markers.forEach((marker, index) => expect(positions[index], marker).toBeGreaterThan(-1));
  expect(positions).toEqual([...positions].sort((a, b) => a - b));
};

const contentTypeFor = (contentTypes: string, path: string): boolean =>
  contentTypes.includes(`PartName="/${path}"`) ||
  contentTypes.includes(`Extension="${path.slice(path.lastIndexOf('.') + 1)}"`);

describe('chart()', () => {
  const every: Array<[string, ChartOptions]> = [
    ['column', { type: 'column', series: [north, south] }],
    ['stacked column', { type: 'column', series: [north, south], stacked: true }],
    ['bar', { type: 'bar', series: [north, south], stacked: 'percent' }],
    ['line', { type: 'line', series: [north, south], markers: true, smooth: true }],
    ['area', { type: 'area', series: [north, south], stacked: true }],
    ['pie', { type: 'pie', series: [north], colors: ['#4472C4', '#ED7D31', '#A5A5A5'] }],
    ['doughnut', { type: 'doughnut', series: [north, south], holeSize: 70 }],
    ['scatter', { type: 'scatter', series: [{ values: 'Data!C2:C4', categories: 'Data!B2:B4' }] }],
    [
      'combo',
      {
        type: 'column',
        series: [north, { ...south, type: 'line', secondaryAxis: true }],
        secondaryYAxis: { title: 'South' },
      },
    ],
  ];

  describe.each(every)('a %s chart', (_label, options) => {
    const { files, text } = write([
      {
        data: SALES,
        options: { name: 'Data' },
        charts: [chart('F2:M18', options)],
        images: [image(PIXEL_PNG, 'O2')],
      },
    ]);

    it('writes well-formed parts with content types and relationship targets', () => {
      const contentTypes = text('[Content_Types].xml');
      for (const path of Object.keys(files).filter(name => !name.startsWith('xl/media/'))) {
        expect(XMLValidator.validate(text(path)), path).toBe(true);
        if (path !== '[Content_Types].xml')
          expect(contentTypeFor(contentTypes, path), path).toBe(true);
      }
      for (const relsPath of Object.keys(files).filter(name => name.endsWith('.rels'))) {
        const directory = relsPath.replace(/_rels\/[^/]+$/, '');
        for (const [, target] of text(relsPath).matchAll(/Target="([^"]+)"/g)) {
          const resolved = new URL(target, `file:///${directory}`).pathname.slice(1);
          expect(files[resolved], `${relsPath} -> ${target}`).toBeDefined();
        }
      }
    });

    it('shares one drawing between the image and the chart', () => {
      expect(
        Object.keys(files).filter(name => /^xl\/drawings\/drawing\d+\.xml$/.test(name))
      ).toEqual(['xl/drawings/drawing1.xml']);
      const drawing = text('xl/drawings/drawing1.xml');
      expect(drawing).toContain('<xdr:pic>');
      expect(drawing).toContain('<xdr:graphicFrame macro="">');
      expect([...drawing.matchAll(/cNvPr id="(\d+)"/g)].map(match => match[1])).toEqual(['2', '3']);
      expect(text('xl/worksheets/sheet1.xml').match(/<drawing /g)).toHaveLength(1);
    });

    it('orders the chart elements as the schema does', () => {
      const xml = text('xl/charts/chart1.xml');
      expectOrdered(xml, [
        '<c:roundedCorners',
        '<c:chart>',
        '<c:autoTitleDeleted',
        '<c:plotArea>',
        '<c:legend>',
        '<c:plotVisOnly',
        '<c:dispBlanksAs',
      ]);
      expectOrdered(xml, ['<c:idx val="0"/>', '<c:order val="0"/>', 'al><c:numRef>']);
    });
  });

  it('caches the values and labels it reads from the workbook', () => {
    const xml = chartXml({ type: 'column', series: [north, south] });
    expect(xml).toContain(
      '<c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>North</c:v></c:pt></c:strCache></c:strRef></c:tx>'
    );
    expect(xml).toContain('<c:tx><c:v>South</c:v></c:tx>');
    expect(xml).toContain(
      '<c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Jan</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt><c:pt idx="2"><c:v>Mar</c:v></c:pt></c:strCache></c:strRef></c:cat>'
    );
    expect(xml).toContain(
      '<c:val><c:numRef><c:f>Data!$C$2:$C$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>80</c:v></c:pt><c:pt idx="1"><c:v>95</c:v></c:pt><c:pt idx="2"><c:v>110</c:v></c:pt></c:numCache></c:numRef></c:val>'
    );
  });

  it('caches dates, formula results, rich text, booleans and errors, and skips empty cells', () => {
    const data = [
      [new Date(2024, 0, 15), { formula: '1+1', result: 2 }],
      [{ richText: [{ text: 'Ri' }, { text: 'ch', bold: true }] }, true],
      [{ error: '#N/A' as const }, null],
      [{ text: 'Plain' }, { formula: 'NOW()' }],
      [false, new Date(2024, 0, 1)],
    ];
    const xml = write([
      {
        data,
        charts: [chart('D1', { type: 'line', series: [{ values: 'B1:B5', categories: 'A1:A5' }] })],
      },
    ]).text('xl/charts/chart1.xml');
    expect(xml).toContain('<c:f>Sheet1!$A$1:$A$5</c:f>');
    expect(xml).toContain(
      '<c:ptCount val="5"/><c:pt idx="0"><c:v>2024-01-15</c:v></c:pt><c:pt idx="1"><c:v>Rich</c:v></c:pt><c:pt idx="2"><c:v>#N/A</c:v></c:pt><c:pt idx="3"><c:v>Plain</c:v></c:pt><c:pt idx="4"><c:v>FALSE</c:v></c:pt>'
    );
    expect(xml).toContain(
      '<c:ptCount val="5"/><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="4"><c:v>45292</c:v></c:pt>'
    );
  });

  it('points at its own sheet when a range has no sheet name, and quotes names that need it', () => {
    const sheets = (name: string): ExcelData[] => [
      { data: [['a']] },
      {
        data: SALES,
        options: { name },
        charts: [chart('F2', { type: 'pie', series: [{ values: 'B2:B4', categories: 'A2:A4' }] })],
      },
    ];
    const formulas = (name: string) =>
      write(sheets(name))
        .text('xl/charts/chart1.xml')
        .match(/<c:f>[^<]*<\/c:f>/g);
    expect(formulas('Plain_name.2')).toEqual([
      '<c:f>Plain_name.2!$A$2:$A$4</c:f>',
      '<c:f>Plain_name.2!$B$2:$B$4</c:f>',
    ]);
    expect(formulas("Bob's sales")?.[0]).toBe("<c:f>'Bob''s sales'!$A$2:$A$4</c:f>");
    expect(formulas('A1')?.[0]).toBe("<c:f>'A1'!$A$2:$A$4</c:f>");
    expect(formulas('R1C1')?.[0]).toBe("<c:f>'R1C1'!$A$2:$A$4</c:f>");
    expect(formulas('Q&A')?.[0]).toBe("<c:f>'Q&amp;A'!$A$2:$A$4</c:f>");
    expect(formulas('')?.[0]).toBe('<c:f>Sheet2!$A$2:$A$4</c:f>');
  });

  it('reads a quoted sheet name and a leading equals sign in a series range', () => {
    const xml = write([
      { data: SALES, options: { name: "Bob's sales" } },
      {
        data: [],
        charts: [
          chart('A1', {
            type: 'column',
            series: [{ values: "='Bob''s sales'!B2:B4", categories: "'Bob''s sales'!$A$2:$A$4" }],
          }),
        ],
      },
    ]).text('xl/charts/chart1.xml');
    expect(xml).toContain("<c:f>'Bob''s sales'!$B$2:$B$4</c:f><c:numCache>");
    expect(xml).toContain('<c:v>170</c:v>');
  });

  it('builds series from a block with a header row and a category column', () => {
    const byColumns = chartXml({
      type: 'column',
      data: 'Data!A1:C4',
      colors: ['#112233', '#445566'],
    });
    expect(byColumns.match(/<c:f>[^<]*<\/c:f>/g)).toEqual([
      '<c:f>Data!$B$1</c:f>',
      '<c:f>Data!$A$2:$A$4</c:f>',
      '<c:f>Data!$B$2:$B$4</c:f>',
      '<c:f>Data!$C$1</c:f>',
      '<c:f>Data!$A$2:$A$4</c:f>',
      '<c:f>Data!$C$2:$C$4</c:f>',
    ]);
    expect(byColumns).toContain('<a:srgbClr val="112233"/>');
    expect(byColumns).toContain('<a:srgbClr val="445566"/>');

    const byRows = chartXml({ type: 'line', data: 'A1:C3', seriesBy: 'rows' });
    expect(byRows.match(/<c:f>[^<]*<\/c:f>/g)).toEqual([
      '<c:f>Data!$A$2</c:f>',
      '<c:f>Data!$B$1:$C$1</c:f>',
      '<c:f>Data!$B$2:$C$2</c:f>',
      '<c:f>Data!$A$3</c:f>',
      '<c:f>Data!$B$1:$C$1</c:f>',
      '<c:f>Data!$B$3:$C$3</c:f>',
    ]);
  });

  it('writes the title, legend, axes, labels and gap width', () => {
    const xml = chartXml({
      type: 'column',
      series: [north],
      title: 'Sales\nby month',
      legend: 'topRight',
      xAxis: { title: 'Month', gridlines: true, numberFormat: '@' },
      yAxis: { title: 'Units', numberFormat: '#,##0', gridlines: false, min: 0, max: 200 },
      dataLabels: { value: true, category: true, seriesName: true },
      gapWidth: 40,
    });
    expect(xml).toContain('<a:t>Sales</a:t></a:r></a:p><a:p>');
    expect(xml).toContain('<c:autoTitleDeleted val="0"/>');
    expect(xml).toContain('<c:legendPos val="tr"/>');
    expect(xml).toContain(
      '<c:scaling><c:orientation val="minMax"/><c:max val="200"/><c:min val="0"/></c:scaling>'
    );
    expect(xml).toContain('<c:numFmt formatCode="#,##0" sourceLinked="0"/>');
    expect(xml).toContain('<c:numFmt formatCode="@" sourceLinked="0"/>');
    expect(xml).toContain('<a:bodyPr rot="-5400000" vert="horz"/>');
    expect(xml).toContain(
      '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="1"/><c:showSerName val="1"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
    );
    expect(xml).toContain('<c:gapWidth val="40"/>');
    expectOrdered(xml.split('<c:catAx>')[1], [
      '<c:majorGridlines/>',
      '<c:title>',
      '<c:numFmt formatCode="@"',
      '<c:crossAx',
      '</c:catAx>',
      '<c:valAx>',
    ]);
    expect(xml.split('<c:valAx>')[1]).not.toContain('<c:majorGridlines/>');
  });

  it('hides the title and the legend when asked', () => {
    const xml = chartXml({
      type: 'pie',
      series: [north],
      legend: false,
      dataLabels: { percent: true },
    });
    expect(xml).toContain('<c:autoTitleDeleted val="1"/>');
    expect(xml).not.toContain('<c:legend>');
    expect(xml).not.toContain('<c:title>');
    expect(xml).not.toContain('Ax>');
    expect(xml).toContain('<c:showPercent val="1"/>');
    expect(xml).toContain('<c:varyColors val="1"/>');
  });

  it('writes stacked groupings with full overlap and a percent axis', () => {
    expect(chartXml({ type: 'column', series: [north], stacked: true })).toContain(
      '<c:grouping val="stacked"/>'
    );
    const percent = chartXml({ type: 'bar', series: [north], stacked: 'percent' });
    expect(percent).toContain('<c:barDir val="bar"/><c:grouping val="percentStacked"/>');
    expect(percent).toContain('<c:overlap val="100"/>');
    expect(percent).toContain('<c:numFmt formatCode="0%" sourceLinked="1"/>');
    expect(percent).toContain('<c:axPos val="l"/>');
    expect(chartXml({ type: 'area', series: [north], stacked: 'percent' })).toContain(
      '<c:grouping val="percentStacked"/>'
    );
    expect(chartXml({ type: 'line', series: [north], stacked: true })).toContain(
      '<c:lineChart><c:grouping val="stacked"/>'
    );
    expect(chartXml({ type: 'area', series: [north] })).toContain('<c:crossBetween val="midCat"/>');
    expect(chartXml({ type: 'column', series: [north], stacked: false })).toContain(
      '<c:grouping val="clustered"/>'
    );
  });

  it('writes line markers, smoothing and colours', () => {
    const plain = chartXml({ type: 'line', series: [{ ...north, color: '#00ff00' }] });
    expect(plain).toContain('<c:marker><c:symbol val="none"/></c:marker>');
    expect(plain).toContain(
      '<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:round/></a:ln></c:spPr>'
    );
    expect(plain).toContain('<c:smooth val="0"/>');
    const marked = chartXml({
      type: 'line',
      series: [{ ...north, color: '#00ff00' }, south],
      markers: true,
      smooth: true,
    });
    expect(marked).toContain('<c:symbol val="circle"/>');
    expect(marked).toContain('<c:smooth val="1"/>');
    expect(marked.match(/<c:marker>/g)).toHaveLength(1);
  });

  it('writes scatter markers and lines', () => {
    const series = [{ values: 'Data!C2:C4', categories: 'Data!B2:B4', color: '#123456' }];
    const markers = chartXml({ type: 'scatter', series, xAxis: { min: 1, max: 200 } });
    expect(markers).toContain('<c:scatterStyle val="lineMarker"/>');
    expect(markers).toContain('<a:ln w="28575" cap="rnd"><a:noFill/><a:round/></a:ln>');
    expect(markers).toContain('<c:xVal><c:numRef><c:f>Data!$B$2:$B$4</c:f>');
    expect(markers).toContain('<c:yVal><c:numRef>');
    expect(markers.match(/<c:valAx>/g)).toHaveLength(2);
    expect(markers).toContain('<c:max val="200"/><c:min val="1"/>');
    const lines = chartXml({ type: 'scatter', series, lines: true, markers: false, smooth: true });
    expect(lines).toContain('<c:scatterStyle val="smoothMarker"/>');
    expect(lines).toContain('<a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:round/>');
    expect(lines).toContain('<c:symbol val="none"/>');
    const plain = chartXml({ type: 'scatter', series: [{ values: 'Data!C2:C4' }], lines: true });
    expect(plain).not.toContain('<c:spPr>');
    expect(plain).not.toContain('<c:xVal>');
  });

  it('writes a combined chart with a secondary axis', () => {
    const xml = chartXml({
      type: 'column',
      series: [
        north,
        { ...south, type: 'line', secondaryAxis: true },
        { values: 'Data!D2:D4', type: 'area' },
      ],
      secondaryYAxis: { numberFormat: '0%', min: 0 },
      yAxis: { title: 'Units' },
    });
    expect(xml.match(/<c:(?:barChart|areaChart|lineChart|catAx|valAx)>/g)).toEqual([
      '<c:barChart>',
      '<c:areaChart>',
      '<c:lineChart>',
      '<c:catAx>',
      '<c:valAx>',
      '<c:valAx>',
      '<c:catAx>',
    ]);
    expect(xml).toContain('<c:axId val="500000003"/><c:axId val="500000004"/></c:lineChart>');
    expect(xml).toContain('<c:crosses val="max"/>');
    expect(xml).toContain('<c:delete val="1"/>');
    expect(xml).toContain('<c:axPos val="r"/>');
    expect(xml).toContain('<c:numFmt formatCode="0%" sourceLinked="0"/>');
    expect(xml).toContain('<c:idx val="2"/><c:order val="2"/>');
    const bars = chartXml({ type: 'bar', series: [north, { ...south, secondaryAxis: true }] });
    expect(bars).toContain('<c:axPos val="t"/>');
    expect(bars.match(/<c:barChart>/g)).toHaveLength(2);
  });

  it('colours pie slices and a doughnut series', () => {
    const pie = chartXml({ type: 'pie', series: [north], colors: ['#FF0000', '#00FF00'] });
    expect(pie).toContain(
      '<c:dPt><c:idx val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt><c:dPt><c:idx val="1"/>'
    );
    const doughnut = chartXml({ type: 'doughnut', series: [{ ...north, color: '#0000FF' }] });
    expect(doughnut).toContain(
      '<c:spPr><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></c:spPr>'
    );
    expect(doughnut).toContain('<c:holeSize val="50"/>');
  });

  it('anchors to one cell at a size in pixels, with a name and a description', () => {
    const { text } = write([
      {
        data: SALES,
        options: { name: 'Data' },
        charts: [
          chart('B2', {
            type: 'column',
            series: [north],
            width: 300,
            height: 100,
            name: 'Sales & co',
            description: 'Monthly "sales"',
          }),
          chart('B20', { type: 'column', series: [north] }),
        ],
      },
    ]);
    const drawing = text('xl/drawings/drawing1.xml');
    expect(drawing).toContain(
      '<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="2857500" cy="952500"/>'
    );
    expect(drawing).toContain('name="Sales &amp; co" descr="Monthly &quot;sales&quot;"');
    expect(drawing).toContain('<a:ext cx="2857500" cy="952500"/></xdr:xfrm>');
    expect(drawing).toContain('<xdr:ext cx="4572000" cy="2743200"/>');
    expect(drawing).toContain('name="Chart 2"');
    expect(text('xl/charts/chart2.xml')).toContain('<c:barChart>');
  });

  it('numbers charts across sheets and keeps notes and tables beside them', () => {
    const { files, text } = write([
      {
        data: SALES,
        options: { name: 'Data' },
        charts: [chart('F2', { type: 'column', series: [north] })],
        notes: [note('A1', 'Header')],
        tables: [table('A1:D4', { name: 'Sales' })],
      },
      {
        data: [],
        charts: [
          chart('A1', { type: 'line', series: [north] }),
          chart('A20', { type: 'area', series: [north] }),
        ],
      },
    ]);
    expect(
      Object.keys(files)
        .filter(name => name.startsWith('xl/charts/'))
        .sort()
    ).toEqual(['xl/charts/chart1.xml', 'xl/charts/chart2.xml', 'xl/charts/chart3.xml']);
    expect(text('xl/drawings/_rels/drawing2.xml.rels')).toContain('Target="../charts/chart3.xml"');
    expectOrdered(text('xl/worksheets/sheet1.xml'), [
      '<drawing ',
      '<legacyDrawing ',
      '<tableParts',
    ]);
  });

  it('leaves the cache out when the data is not there', () => {
    const xml = chartXml({
      type: 'column',
      series: [{ values: 'Data!B10:B12', categories: 'Data!A10:A12' }],
    });
    expect(xml).toContain(
      '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/></c:numCache>'
    );
  });

  it('uses the cached result of a series name when its cell is empty', () => {
    const xml = chartXml({
      type: 'column',
      series: [{ name: { formula: 'Data!$H$1', result: 'Kept' }, values: 'Data!B2:B4' }],
    });
    expect(xml).toContain(
      '<c:f>Data!$H$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Kept</c:v>'
    );
  });

  it('still places images in the streaming writer, which takes no charts', async () => {
    const files = unzipSync(
      await streamToBuffer(
        createExcelWorkbookStream([{ rows: [['a']], images: [image(PIXEL_PNG, 'A1')] }])
      )
    );
    expect(files['xl/media/image1.png']).toEqual(PIXEL_PNG);
    expect(Object.keys(files).some(name => name.startsWith('xl/charts/'))).toBe(false);
  });

  describe('rejects', () => {
    const cases: Array<[string, () => unknown, string | RegExp]> = [
      [
        'no options',
        () => chart('A1', undefined as unknown as ChartOptions),
        'chart() needs options',
      ],
      [
        'an unknown type',
        () => chart('A1', { type: 'radar' as 'line', series: [north] }),
        'Unknown chart type "radar"',
      ],
      [
        'a bad anchor',
        () => chart('nope', { type: 'line', series: [north] }),
        'Invalid range format',
      ],
      ['no series', () => chart('A1', { type: 'line' }), 'at least one series'],
      [
        'series and data',
        () => chart('A1', { type: 'line', series: [north], data: 'A1:B2' }),
        'not both',
      ],
      [
        'series that is not an array',
        () => chart('A1', { type: 'line', series: {} as never }),
        'series must be an array',
      ],
      [
        'a series that is not an object',
        () => chart('A1', { type: 'line', series: [null as never] }),
        'Series 1 must be an object',
      ],
      [
        'values that are not a range',
        () => chart('A1', { type: 'line', series: [{ values: 'Data!Total' }] }),
        `Series 1 values "Data!Total" must be a cell range`,
      ],
      [
        'values that are not a string',
        () => chart('A1', { type: 'line', series: [{ values: 3 as never }] }),
        'Series 1 values "3" must be a cell range',
      ],
      [
        'a block of values',
        () => chart('A1', { type: 'line', series: [{ values: 'B2:C4' }] }),
        'must be one row or one column',
      ],
      [
        'categories that are not a range',
        () => chart('A1', { type: 'line', series: [{ values: 'B2:B4', categories: 'x' }] }),
        'Series 1 categories "x"',
      ],
      [
        'a name that is neither text nor a formula',
        () => chart('A1', { type: 'line', series: [{ values: 'B2:B4', name: 3 as never }] }),
        'name must be text or { formula }',
      ],
      [
        'a name formula that is not a range',
        () =>
          chart('A1', { type: 'line', series: [{ values: 'B2:B4', name: { formula: 'SUM(1)' } }] }),
        'Series 1 name',
      ],
      [
        'a name result that is not text',
        () =>
          chart('A1', {
            type: 'line',
            series: [{ values: 'B2:B4', name: { formula: 'A1', result: 1 as never } }],
          }),
        'name result must be a string',
      ],
      [
        'a bad colour',
        () => chart('A1', { type: 'line', series: [{ values: 'B2:B4', color: 'blue' }] }),
        'Invalid colour "blue"',
      ],
      [
        'a colour that is not a string',
        () => chart('A1', { type: 'line', series: [{ values: 'B2:B4', color: 1 as never }] }),
        'Series 1 color must be a colour',
      ],
      [
        'colors that are not an array',
        () => chart('A1', { type: 'pie', series: [north], colors: '#FFF' as never }),
        'colors must be an array',
      ],
      [
        'a series type on a bar chart',
        () => chart('A1', { type: 'bar', series: [{ ...north, type: 'line' }] }),
        'cannot mix series types',
      ],
      [
        'an unknown series type',
        () => chart('A1', { type: 'column', series: [{ ...north, type: 'pie' as never }] }),
        "type must be 'column', 'line' or 'area'",
      ],
      [
        'a secondary axis on a pie',
        () => chart('A1', { type: 'pie', series: [{ ...north, secondaryAxis: true }] }),
        'has no secondary axis',
      ],
      [
        'secondaryAxis that is not boolean',
        () => chart('A1', { type: 'line', series: [{ ...north, secondaryAxis: 1 as never }] }),
        'secondaryAxis must be true or false',
      ],
      [
        'every series on the secondary axis',
        () => chart('A1', { type: 'line', series: [{ ...north, secondaryAxis: true }] }),
        'primary axis',
      ],
      [
        'two series on a pie',
        () => chart('A1', { type: 'pie', series: [north, south] }),
        'one series, not 2',
      ],
      [
        'too many series',
        () => chart('A1', { type: 'line', series: Array.from({ length: 256 }, () => north) }),
        'at most 255 series',
      ],
      [
        'a bad stacked value',
        () => chart('A1', { type: 'column', series: [north], stacked: 'yes' as never }),
        "stacked must be true, false or 'percent'",
      ],
      [
        'stacking a pie',
        () => chart('A1', { type: 'pie', series: [north], stacked: true }),
        'cannot be stacked',
      ],
      [
        'a bad legend',
        () => chart('A1', { type: 'line', series: [north], legend: 'middle' as never }),
        'legend must be false or one of',
      ],
      [
        'a legend named after an object key',
        () => chart('A1', { type: 'line', series: [north], legend: 'toString' as never }),
        'legend must be false or one of',
      ],
      [
        'axes on a pie',
        () => chart('A1', { type: 'pie', series: [north], xAxis: {} }),
        'This chart has no xAxis',
      ],
      [
        'an axis that is not an object',
        () => chart('A1', { type: 'line', series: [north], yAxis: 'x' as never }),
        'yAxis must be an object',
      ],
      [
        'an axis title that is not text',
        () => chart('A1', { type: 'line', series: [north], yAxis: { title: 1 as never } }),
        'yAxis title must be a string',
      ],
      [
        'an empty number format',
        () => chart('A1', { type: 'line', series: [north], yAxis: { numberFormat: '' } }),
        'numberFormat must be a format code',
      ],
      [
        'gridlines that are not boolean',
        () => chart('A1', { type: 'line', series: [north], xAxis: { gridlines: 'y' as never } }),
        'xAxis gridlines must be true or false',
      ],
      [
        'a bound on a category axis',
        () => chart('A1', { type: 'line', series: [north], xAxis: { min: 1 } }),
        'xAxis has categories, so it takes no min',
      ],
      [
        'a bound that is not a number',
        () => chart('A1', { type: 'line', series: [north], yAxis: { max: Infinity } }),
        'yAxis max Infinity must be a number',
      ],
      [
        'min above max',
        () => chart('A1', { type: 'line', series: [north], yAxis: { min: 5, max: 5 } }),
        'min 5 must be below max 5',
      ],
      [
        'a secondary axis without secondary series',
        () => chart('A1', { type: 'line', series: [north], secondaryYAxis: {} }),
        'This chart has no secondaryYAxis',
      ],
      [
        'data labels that are not an object',
        () => chart('A1', { type: 'line', series: [north], dataLabels: true as never }),
        'dataLabels must be an object',
      ],
      [
        'a data label flag that is not boolean',
        () => chart('A1', { type: 'line', series: [north], dataLabels: { value: 1 as never } }),
        'dataLabels.value must be true or false',
      ],
      [
        'percent labels off a pie',
        () => chart('A1', { type: 'column', series: [north], dataLabels: { percent: true } }),
        'need a pie or doughnut',
      ],
      [
        'a gap width on a line',
        () => chart('A1', { type: 'line', series: [north], gapWidth: 10 }),
        'gapWidth does not apply to a line chart',
      ],
      [
        'a gap width out of range',
        () => chart('A1', { type: 'column', series: [north], gapWidth: 501 }),
        'gapWidth 501 must be a whole number from 0 to 500',
      ],
      [
        'a hole size on a pie',
        () => chart('A1', { type: 'pie', series: [north], holeSize: 50 }),
        'holeSize does not apply',
      ],
      [
        'a hole size out of range',
        () => chart('A1', { type: 'doughnut', series: [north], holeSize: 5 }),
        'holeSize 5',
      ],
      [
        'markers on a column chart',
        () => chart('A1', { type: 'column', series: [north], markers: true }),
        'markers does not apply',
      ],
      [
        'markers that are not boolean',
        () => chart('A1', { type: 'line', series: [north], markers: 'y' as never }),
        'markers must be true or false',
      ],
      [
        'lines on a line chart',
        () => chart('A1', { type: 'line', series: [north], lines: true }),
        'lines does not apply',
      ],
      [
        'smooth on an area chart',
        () => chart('A1', { type: 'area', series: [north], smooth: true }),
        'smooth does not apply',
      ],
      [
        'a scatter chart with nothing to draw',
        () => chart('A1', { type: 'scatter', series: [north], markers: false }),
        'needs markers or lines',
      ],
      [
        'a title that is not text',
        () => chart('A1', { type: 'line', series: [north], title: 3 as never }),
        'title must be a string',
      ],
      [
        'a bad width',
        () => chart('A1', { type: 'line', series: [north], width: 0 }),
        'Chart width 0',
      ],
      [
        'a bad height',
        () => chart('A1', { type: 'line', series: [north], height: 40000 }),
        'Chart height 40000',
      ],
      [
        'a name that is not text',
        () => chart('A1', { type: 'line', series: [north], name: 1 as never }),
        'Chart name must be a string',
      ],
      [
        'a description that is not text',
        () => chart('A1', { type: 'line', series: [north], description: 1 as never }),
        'Chart description must be a string',
      ],
      [
        'data with one row',
        () => chart('A1', { type: 'line', data: 'A1:C1' }),
        'at least two rows and two columns',
      ],
      [
        'data that is not a range',
        () => chart('A1', { type: 'line', data: 'x' }),
        'data "x" must be a cell range',
      ],
      [
        'a bad seriesBy',
        () => chart('A1', { type: 'line', data: 'A1:C3', seriesBy: 'cells' as never }),
        "seriesBy must be 'columns' or 'rows'",
      ],
    ];

    it.each(cases)('%s', (_label, create, message) => {
      expect(create).toThrow(message);
      try {
        create();
      } catch (error) {
        expect((error as { code?: string }).code).toBe('INVALID_INPUT');
      }
    });

    it('a series on a sheet that is not in the workbook', () => {
      expect(() =>
        new ExcelWriter().createWorkbookBuffer([
          {
            data: [],
            charts: [chart('A1', { type: 'line', series: [{ values: 'Missing!B2:B4' }] })],
          },
        ])
      ).toThrow('A chart series points at sheet "Missing", which is not in the workbook');
    });

    it('a chart entry not made with chart()', () => {
      expect(() =>
        new ExcelWriter().createWorkbookBuffer([{ data: [], charts: [{} as never] }])
      ).toThrow('Create each entry of charts with chart()');
      expect(() =>
        new ExcelWriter().createWorkbookBuffer([
          { data: [], images: [image(PIXEL_PNG, 'A1')], charts: [{ drawingPackage: {} } as never] },
        ])
      ).toThrow('Create each entry of charts with chart()');
      expect(() =>
        new ExcelWriter().createWorkbookBuffer([
          {
            data: [],
            images: [{} as never],
            charts: [chart('A1', { type: 'line', series: [{ values: 'Sheet1!A1:A2' }] })],
          },
        ])
      ).toThrow('Create each entry of images with image()');
    });
  });
});
