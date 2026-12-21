import { describe, expect, it } from 'vitest';
import { ALL_PARTS } from './helpers/workbook-parts';
import { strFromU8, unzipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelReader,
  ExcelWriter,
  Workbook,
  dataBar,
  iconSet,
  parseExcel,
  readFormatExtensions,
  table,
} from '../src';
import type { ConditionalFormat, DataBarOptions, IconSetOptions } from '../src';
import { buildXlsx } from './helpers/xlsx';
import { part } from './helpers/read';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const LINK = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
const FORMATTINGS = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';
const id = (n: number) =>
  `{9A5D7E00-0E14-4F2B-8C1D-${n.toString(16).toUpperCase().padStart(12, '0')}}`;

const write = (conditionalFormats: ConditionalFormat[]) =>
  new ExcelWriter().createWorkbookBuffer([{ data: [[1], [-2], [3]], conditionalFormats }]);

const sheetXml = (formats: ConditionalFormat[]) => part(write(formats), 'xl/worksheets/sheet1.xml');

const readBack = (bytes: Uint8Array) =>
  parseExcel(bytes, { formatExtensions: readFormatExtensions() }).sheets[0].conditionalFormats;

const extensionBlock = (rule: string, sqref = 'A1:A3') =>
  `<x14:conditionalFormatting xmlns:xm="${XM}">${rule}<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;

describe('dataBar()', () => {
  it('returns a plain 2007 rule when no Excel 2010 option is set', () => {
    const rule = dataBar('a3:a1', {
      color: '#63BE7B',
      showValue: false,
      unknown: 1,
    } as DataBarOptions);
    expect(rule).toEqual({ type: 'dataBar', range: 'A1:A3', color: '#63BE7B', showValue: false });
    expect(sheetXml([rule])).toBe(
      sheetXml([{ type: 'dataBar', range: 'A1:A3', color: '#63BE7B', showValue: false }])
    );
    expect(dataBar('A1')).toEqual({ type: 'dataBar', range: 'A1' });
  });

  it('writes the 2007 rule with a link and the Excel 2010 rule at the end of the sheet', () => {
    const xml = sheetXml([dataBar('A1:A3', { gradient: false })]);
    expect(xml).toContain(
      `<conditionalFormatting sqref="A1:A3">\n    <cfRule type="dataBar" priority="1">\n      <dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="${LINK}" xmlns:x14="${X14}"><x14:id>${id(1)}</x14:id></ext></extLst>\n    </cfRule>\n  </conditionalFormatting>`
    );
    expect(xml).toContain(
      `\n  <extLst><ext uri="${FORMATTINGS}" xmlns:x14="${X14}"><x14:conditionalFormattings>${extensionBlock(
        `<x14:cfRule type="dataBar" id="${id(1)}"><x14:dataBar gradient="0"><x14:cfvo type="min"/><x14:cfvo type="max"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule>`
      )}</x14:conditionalFormattings></ext></extLst>\n</worksheet>`
    );
    expect(XMLValidator.validate(xml)).toBe(true);
  });

  it('writes every Excel 2010 option', () => {
    const xml = sheetXml([
      dataBar('A1:A3', {
        color: '#5B9BD5',
        min: { type: 'autoMin' },
        max: { type: 'num', value: 10 },
        showValue: false,
        gradient: false,
        borderColor: '#1F4E79',
        negativeFillColor: '#C00000',
        negativeBorderColor: '#7F0000',
        axisColor: '#808080',
        axisPosition: 'middle',
        direction: 'rightToLeft',
        minLength: 0,
        maxLength: 100,
      }),
    ]);
    expect(xml).toContain(
      '<dataBar showValue="0"><cfvo type="min"/><cfvo type="num" val="10"/><color rgb="FF5B9BD5"/></dataBar>'
    );
    expect(xml).toContain(
      `<x14:cfRule type="dataBar" id="${id(1)}"><x14:dataBar minLength="0" maxLength="100" showValue="0" border="1" gradient="0" direction="rightToLeft" negativeBarBorderColorSameAsPositive="0" axisPosition="middle"><x14:cfvo type="autoMin"/><x14:cfvo type="num"><xm:f>10</xm:f></x14:cfvo><x14:borderColor rgb="FF1F4E79"/><x14:negativeFillColor rgb="FFC00000"/><x14:negativeBorderColor rgb="FF7F0000"/><x14:axisColor rgb="FF808080"/></x14:dataBar></x14:cfRule>`
    );
  });

  it('writes formula thresholds and the default negative border', () => {
    const xml = sheetXml([
      dataBar('A1:A3', {
        min: { type: 'formula', value: '=$B$1&"<"' },
        max: { type: 'autoMax' },
        borderColor: '#000',
        direction: 'context',
        axisPosition: 'automatic',
      }),
    ]);
    expect(xml).toContain(
      '<cfvo type="formula" val="$B$1&amp;&quot;&lt;&quot;"/><cfvo type="max"/>'
    );
    expect(xml).toContain(
      '<x14:dataBar border="1" negativeBarBorderColorSameAsPositive="0"><x14:cfvo type="formula"><xm:f>$B$1&amp;&quot;&lt;&quot;</xm:f></x14:cfvo><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF000000"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar>'
    );
  });

  it.each([
    [{ color: 'blue' }, 'Invalid colour "blue"'],
    [{ axisColor: '#12' }, 'Invalid colour "#12"'],
    [
      { negativeBorderColor: '#FF0000' },
      'negativeBorderColor of the data bar at A1:A3 needs borderColor',
    ],
    [{ min: { type: 'autoMax' } }, 'Unknown threshold type "autoMax" at A1:A3'],
    [{ max: { type: 'autoMin' } }, 'Unknown threshold type "autoMin"'],
    [{ max: { type: 'num' } }, 'Threshold "num" at A1:A3 needs a number or a formula'],
    [{ minLength: -1 }, 'minLength of the data bar at A1:A3 must be a whole number from 0 to 100'],
    [{ maxLength: 101 }, 'maxLength of the data bar'],
    [{ minLength: 1.5 }, 'minLength of the data bar'],
    [
      { minLength: 60, maxLength: 50 },
      'The data bar at A1:A3 needs minLength (default 10) at most maxLength (default 90)',
    ],
    [{ minLength: 95 }, 'needs minLength (default 10) at most maxLength'],
    [{ maxLength: 5 }, 'needs minLength (default 10) at most maxLength'],
    [
      { axisPosition: 'left' },
      'axisPosition of the data bar at A1:A3 must be automatic, middle, none',
    ],
    [
      { direction: 'up' },
      'direction of the data bar at A1:A3 must be context, leftToRight, rightToLeft',
    ],
  ])('rejects %j', (options, message) => {
    expect(() => dataBar('A1:A3', options as DataBarOptions)).toThrow(message);
  });

  it('rejects a bad range', () => {
    expect(() => dataBar('nope')).toThrow('Invalid range format');
  });
});

describe('iconSet()', () => {
  it('returns a plain 2007 rule for an Excel 2007 set', () => {
    const rule = iconSet('A1:A3', { iconSet: '3Arrows', reverse: true });
    expect(rule).toEqual({ type: 'iconSet', range: 'A1:A3', iconSet: '3Arrows', reverse: true });
    expect(sheetXml([rule])).toContain('<iconSet iconSet="3Arrows" reverse="1">');
  });

  it.each([
    ['3Stars', ['0', '33', '67']],
    ['3Triangles', ['0', '33', '67']],
    ['5Boxes', ['0', '20', '40', '60', '80']],
  ] as const)('writes %s only in the Excel 2010 list', (name, values) => {
    const xml = sheetXml([iconSet('A1:A3', { iconSet: name })]);
    expect(xml).not.toContain('<conditionalFormatting');
    expect(xml).toContain(
      extensionBlock(
        `<x14:cfRule type="iconSet" priority="1" id="${id(1)}"><x14:iconSet iconSet="${name}">${values
          .map(value => `<x14:cfvo type="percent"><xm:f>${value}</xm:f></x14:cfvo>`)
          .join('')}</x14:iconSet></x14:cfRule>`
      )
    );
  });

  it('writes a custom icon set with its options', () => {
    const xml = sheetXml([
      iconSet('A1:A3', {
        iconSet: '3Arrows',
        reverse: true,
        showValue: false,
        thresholds: [{ type: 'min' }, { type: 'num', value: 0 }, { type: 'percentile', value: 90 }],
        icons: [
          { set: '3Flags', index: 0 },
          { set: 'NoIcons', index: 0 },
          { set: '5Boxes', index: 4 },
        ],
      }),
    ]);
    expect(xml).toContain(
      `<x14:cfRule type="iconSet" priority="1" id="${id(1)}"><x14:iconSet iconSet="3Arrows" showValue="0" reverse="1" custom="1"><x14:cfvo type="min"/><x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percentile"><xm:f>90</xm:f></x14:cfvo><x14:cfIcon iconSet="3Flags" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="5Boxes" iconId="4"/></x14:iconSet></x14:cfRule>`
    );
  });

  it('copies the thresholds and icons it is given', () => {
    const thresholds = [
      { type: 'percent' as const, value: 0 },
      { type: 'percent' as const, value: 50 },
      { type: 'max' as const },
    ];
    const icons = [
      { set: '3Stars' as const, index: 0, extra: true },
      { set: '3Stars' as const, index: 1 },
      { set: '3Stars' as const, index: 2 },
    ];
    const rule = iconSet('A1:A3', { iconSet: '3Stars', thresholds, icons });
    expect(rule.thresholds).not.toBe(thresholds);
    expect(rule.icons?.[0]).toEqual({ set: '3Stars', index: 0 });
  });

  it.each([
    [{ iconSet: '3Moons' }, 'Unknown icon set "3Moons" at A1:A3'],
    [{}, 'Unknown icon set "undefined"'],
    [
      { iconSet: '5Boxes', thresholds: [{ type: 'min' }] },
      'Icon set 5Boxes at A1:A3 needs 5 thresholds',
    ],
    [
      { iconSet: '3Stars', thresholds: [{ type: 'min' }, { type: 'num' }, { type: 'max' }] },
      'Threshold "num" at A1:A3 needs a number',
    ],
    [{ iconSet: '3Stars', icons: [] }, 'icons of the icon set at A1:A3 needs 3 entries'],
    [{ iconSet: '3Stars', icons: 'all' }, 'needs 3 entries'],
    [
      {
        iconSet: '3Stars',
        icons: [
          { set: '3Flags', index: 3 },
          { set: 'NoIcons', index: 0 },
          { set: 'NoIcons', index: 0 },
        ],
      },
      'Icon {"set":"3Flags","index":3} at A1:A3 must name an icon set, or NoIcons, and an index within it',
    ],
    [
      { iconSet: '3Stars', icons: [{ set: 'NoIcons', index: 1 }, null, null] },
      'Icon {"set":"NoIcons","index":1}',
    ],
    [{ iconSet: '3Stars', icons: [null, null, null] }, 'Icon null'],
    [
      { iconSet: '3Stars', icons: [{ set: '3Moons', index: 0 }, null, null] },
      'Icon {"set":"3Moons","index":0}',
    ],
    [
      { iconSet: '3Stars', icons: [{ set: '3Flags', index: 0.5 }, null, null] },
      'Icon {"set":"3Flags","index":0.5}',
    ],
    [
      { iconSet: '3Stars', icons: [{ set: '3Flags', index: -1 }, null, null] },
      'Icon {"set":"3Flags","index":-1}',
    ],
  ])('rejects %j', (options, message) => {
    expect(() => iconSet('A1:A3', options as unknown as IconSetOptions)).toThrow(message);
  });

  it('rejects a missing options object', () => {
    expect(() => iconSet('A1', undefined as unknown as IconSetOptions)).toThrow('Unknown icon set');
  });
});

describe('Excel 2010 options without the helpers', () => {
  it.each([
    [{ type: 'dataBar', range: 'A1', gradient: false }, 'dataBar()'],
    [{ type: 'dataBar', range: 'A1', minLength: 0 }, 'dataBar()'],
    [{ type: 'dataBar', range: 'A1', min: { type: 'autoMin' } }, 'dataBar()'],
    [{ type: 'iconSet', range: 'A1', iconSet: '3Triangles' }, 'iconSet()'],
    [{ type: 'iconSet', range: 'A1', iconSet: '3Arrows', icons: [] }, 'iconSet()'],
  ])('refuses %j', (format, helper) => {
    expect(() => write([format as ConditionalFormat])).toThrow(
      `Write the Excel 2010 options at A1 with ${helper}`
    );
  });

  it('ignores Excel 2010 options left undefined', () => {
    expect(() =>
      write([{ type: 'dataBar', range: 'A1', gradient: undefined, borderColor: undefined }])
    ).not.toThrow();
    expect(() =>
      write([{ type: 'iconSet', range: 'A1', iconSet: '3TrafficLights1', icons: undefined }])
    ).not.toThrow();
  });
});

describe('Excel 2010 rules in a workbook', () => {
  it('keeps priorities across both lists and numbers ids across sheets', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      {
        data: [[1]],
        conditionalFormats: [
          iconSet('A1', { iconSet: '3Stars' }),
          { type: 'colorScale', range: 'A1', colors: ['#FFFFFF', '#000000'] },
          dataBar('A1', { gradient: false }),
        ],
      },
      { data: [[1]], conditionalFormats: [dataBar('A1', { borderColor: '#000000' })] },
      { data: [[1]], conditionalFormats: [{ type: 'dataBar', range: 'A1' }] },
    ]);
    const first = part(bytes, 'xl/worksheets/sheet1.xml');
    expect(first).toContain('<cfRule type="colorScale" priority="2">');
    expect(first).toContain(`<cfRule type="dataBar" priority="3">`);
    expect(first).toContain(`<x14:cfRule type="iconSet" priority="1" id="${id(1)}">`);
    expect(first).toContain(`<x14:cfRule type="dataBar" id="${id(2)}">`);
    expect(part(bytes, 'xl/worksheets/sheet2.xml')).toContain(`<x14:id>${id(3)}</x14:id>`);
    expect(part(bytes, 'xl/worksheets/sheet3.xml')).not.toContain('extLst');
  });

  it('puts the list after the table parts, last in the worksheet', () => {
    const xml = part(
      new ExcelWriter().createWorkbookBuffer([
        {
          data: [['A'], [1], [2]],
          tables: [table('A1:A3', { name: 'T' })],
          conditionalFormats: [dataBar('A2:A3', { gradient: false })],
          options: { autoFilter: undefined },
        },
      ]),
      'xl/worksheets/sheet1.xml'
    );
    const tableParts = xml.indexOf('<tableParts');
    const list = xml.indexOf(`<extLst><ext uri="${FORMATTINGS}"`);
    expect(tableParts).toBeGreaterThan(0);
    expect(list).toBeGreaterThan(tableParts);
    expect(xml.slice(list)).toMatch(/<\/extLst>\n<\/worksheet>$/);
    expect(XMLValidator.validate(xml)).toBe(true);
  });
});

describe('reading Excel 2010 rules', () => {
  const everything: ConditionalFormat[] = [
    dataBar('A1:A3', {
      color: '#5B9BD5',
      min: { type: 'autoMin' },
      max: { type: 'percentile', value: 95 },
      showValue: false,
      gradient: false,
      borderColor: '#1F4E79',
      negativeFillColor: '#C00000',
      negativeBorderColor: '#7F0000',
      axisColor: '#808080',
      axisPosition: 'none',
      direction: 'leftToRight',
      minLength: 0,
      maxLength: 100,
    }),
    iconSet('A1:A3', { iconSet: '3Stars', reverse: true, showValue: false }),
    { type: 'cellValue', range: 'A1:A3', operator: 'greaterThan', value: 1, style: { bold: true } },
    iconSet('A1:A3', {
      iconSet: '4Arrows',
      thresholds: [
        { type: 'percent', value: 0 },
        { type: 'num', value: 1.5 },
        { type: 'formula', value: '$B$1' },
        { type: 'percentile', value: 75 },
      ],
      icons: [
        { set: '4Arrows', index: 0 },
        { set: 'NoIcons', index: 0 },
        { set: '3Triangles', index: 1 },
        { set: '5Boxes', index: 4 },
      ],
    }),
    dataBar('A1:A3', { min: { type: 'num', value: 0 }, max: { type: 'autoMax' } }),
  ];

  const strip = (formats: ConditionalFormat[]) =>
    formats.map(format => {
      const copy = { ...format } as Record<string, unknown>;
      delete copy.extension;
      return copy;
    });

  it('reads back what it writes, in priority order', () => {
    expect(readBack(write(everything))).toEqual([
      strip(everything)[0],
      {
        ...strip(everything)[1],
        thresholds: [
          { type: 'percent', value: 0 },
          { type: 'percent', value: 33 },
          { type: 'percent', value: 67 },
        ],
      },
      ...strip(everything).slice(2, 4),
      {
        type: 'dataBar',
        range: 'A1:A3',
        color: '#638EC6',
        min: { type: 'num', value: 0 },
        max: { type: 'autoMax' },
      },
    ]);
  });

  it('reads only the 2007 parts without the option', () => {
    expect(parseExcel(write(everything)).sheets[0].conditionalFormats).toEqual([
      {
        type: 'dataBar',
        range: 'A1:A3',
        color: '#5B9BD5',
        max: { type: 'percentile', value: 95 },
        showValue: false,
      },
      everything[2],
      { type: 'dataBar', range: 'A1:A3', color: '#638EC6', min: { type: 'num', value: 0 } },
    ]);
  });

  it('accepts the part through ExcelReader and refuses anything else', () => {
    expect(
      new ExcelReader({ formatExtensions: readFormatExtensions() }).parseFromBuffer(
        write(everything)
      ).sheets[0].conditionalFormats
    ).toHaveLength(5);
    expect(
      () => new ExcelReader({ formatExtensions: {} as ReturnType<typeof readFormatExtensions> })
    ).toThrow('Create formatExtensions with readFormatExtensions() from excel-bridge');
  });

  const fromExcel = (rules: string, extensions: string) =>
    readBack(
      buildXlsx(
        `<sheetData/>${rules}<extLst><ext uri="${FORMATTINGS}" xmlns:x14="${X14}"><x14:conditionalFormattings>${extensions}</x14:conditionalFormattings></ext></extLst>`,
        {},
        {
          styles: `<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`,
        }
      )
    );

  const link = (ruleId: string) =>
    `<extLst><ext uri="${LINK}" xmlns:x14="${X14}"><x14:id>${ruleId}</x14:id></ext></extLst>`;

  it('reads a data bar as Excel 2016 writes it', () => {
    expect(
      fromExcel(
        `<conditionalFormatting sqref="B2:B9"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>${link('{A}')}</cfRule></conditionalFormatting>`,
        extensionBlock(
          '<x14:cfRule type="dataBar" id="{A}"><x14:dataBar minLength="0" maxLength="100" border="1" negativeBarBorderColorSameAsPositive="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:negativeBorderColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule>',
          'B2:B9'
        )
      )
    ).toEqual([
      {
        type: 'dataBar',
        range: 'B2:B9',
        color: '#638EC6',
        min: { type: 'autoMin' },
        max: { type: 'autoMax' },
        borderColor: '#638EC6',
        minLength: 0,
        maxLength: 100,
      },
    ]);
  });

  it('reads colours that follow the positive bar and default ones', () => {
    expect(
      fromExcel(
        `<conditionalFormatting sqref="B2:B9"><cfRule type="dataBar" priority="1"><dataBar showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF00B050"/></dataBar>${link('{A}')}</cfRule></conditionalFormatting>`,
        extensionBlock(
          '<x14:cfRule type="dataBar" id="{A}"><x14:dataBar minLength="7" maxLength="250" border="1" negativeBarColorSameAsPositive="1" gradient="false" direction="sideways" axisPosition="left"><x14:cfvo type="min"/><x14:cfvo type="max"/><x14:axisColor rgb="ff000000"/></x14:dataBar></x14:cfRule>',
          'B2:B9'
        )
      )
    ).toEqual([
      {
        type: 'dataBar',
        range: 'B2:B9',
        color: '#00B050',
        showValue: false,
        gradient: false,
        borderColor: '#00B050',
        negativeFillColor: '#00B050',
        negativeBorderColor: '#00B050',
        minLength: 7,
      },
    ]);
  });

  it('keeps the 2007 rule when its Excel 2010 rule cannot be read', () => {
    expect(
      fromExcel(
        `<conditionalFormatting sqref="B2"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>${link('{A}')}</cfRule><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>${link('{B}')}</cfRule></conditionalFormatting>`,
        extensionBlock(
          '<x14:cfRule type="dataBar" id="{A}"><x14:dataBar minLength="80" maxLength="20"><x14:cfvo type="autoMax"/><x14:cfvo type="max"/></x14:dataBar></x14:cfRule><x14:cfRule type="dataBar" id="{B}"><x14:dataBar minLength="80" maxLength="20"><x14:cfvo type="min"/><x14:cfvo type="num"><xm:f>5</xm:f></x14:cfvo></x14:dataBar></x14:cfRule>',
          'B2'
        )
      )
    ).toEqual([
      { type: 'dataBar', range: 'B2', color: '#638EC6' },
      { type: 'dataBar', range: 'B2', color: '#638EC6', max: { type: 'num', value: 5 } },
    ]);
  });

  it('reads a data bar that only the Excel 2010 list holds, with a theme colour', () => {
    const theme = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme><a:dk1><a:sysClr lastClr="000000"/></a:dk1><a:lt1><a:sysClr lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`;
    const bytes = buildXlsx(
      `<sheetData/><extLst><ext uri="${FORMATTINGS}"><x14:conditionalFormattings>${extensionBlock(
        '<x14:cfRule type="dataBar" priority="1" id="{C}"><x14:dataBar><x14:cfvo type="min"/><x14:cfvo type="formula"><xm:f>$Z$1</xm:f></x14:cfvo><x14:fillColor theme="4"/></x14:dataBar></x14:cfRule><x14:cfRule type="dataBar" id="{D}"><x14:dataBar><x14:cfvo type="min"/><x14:cfvo type="max"/></x14:dataBar></x14:cfRule>',
        'C1:C5'
      )}</x14:conditionalFormattings></ext></extLst>`,
      { 'xl/theme/theme1.xml': new TextEncoder().encode(theme) }
    );
    expect(readBack(bytes)).toEqual([
      {
        type: 'dataBar',
        range: 'C1:C5',
        color: '#4472C4',
        max: { type: 'formula', value: '$Z$1' },
      },
    ]);
  });

  it('places Excel 2010 rules among the others by priority', () => {
    const cell = (priority: number) =>
      `<cfRule type="expression" dxfId="0" priority="${priority}"><formula>A1&gt;${priority}</formula></cfRule>`;
    const stars = (priority: string, name = '3Stars') =>
      `<x14:cfRule type="iconSet" priority="${priority}" id="{${priority}}"><x14:iconSet iconSet="${name}"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule>`;
    const formats = fromExcel(
      `<conditionalFormatting sqref="A1">${cell(2)}${cell(4)}</conditionalFormatting>`,
      extensionBlock(stars('3') + stars('1') + stars('9') + stars('x'), 'A1') +
        `<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="5"/></x14:conditionalFormatting>`
    );
    expect(formats?.map(format => (format.type === 'iconSet' ? 'stars' : format.type))).toEqual([
      'stars',
      'expression',
      'stars',
      'expression',
      'stars',
      'stars',
    ]);
  });

  it.each([
    [
      'an unknown set',
      '<x14:iconSet iconSet="3Moons"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo></x14:iconSet>',
    ],
    [
      'too few thresholds',
      '<x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo></x14:iconSet>',
    ],
    [
      'an automatic threshold',
      '<x14:iconSet iconSet="3Stars"><x14:cfvo type="autoMin"/><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet>',
    ],
    [
      'an empty value',
      '<x14:iconSet iconSet="3Stars"><x14:cfvo type="num"/><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet>',
    ],
    [
      'a bad custom icon',
      '<x14:iconSet iconSet="3Stars" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo><x14:cfIcon iconSet="3Flags" iconId="9"/><x14:cfIcon/><x14:cfIcon/></x14:iconSet>',
    ],
    ['no icon set element', ''],
  ])('skips an icon set with %s', (_, body) => {
    expect(
      fromExcel(
        '',
        extensionBlock(`<x14:cfRule type="iconSet" priority="1" id="{E}">${body}</x14:cfRule>`)
      )
    ).toBeUndefined();
  });

  it('skips Excel 2010 rule types it does not model and blocks without a range', () => {
    expect(
      fromExcel(
        '',
        extensionBlock(
          '<x14:cfRule type="expression" priority="1" id="{F}"><xm:f>A1</xm:f></x14:cfRule>'
        ) +
          '<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="2"/><xm:sqref> </xm:sqref></x14:conditionalFormatting>'
      )
    ).toBeUndefined();
  });

  it('reads a default icon set and a linked icon set rule', () => {
    expect(
      fromExcel(
        `<conditionalFormatting sqref="A1"><cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>${link('{G}')}</cfRule></conditionalFormatting><conditionalFormatting><cfRule type="dataBar"/></conditionalFormatting>`,
        extensionBlock(
          '<x14:cfRule type="iconSet" id="{G}"><x14:iconSet reverse="true"><x14:cfvo type="min"/><x14:cfvo type="percent"><xm:f> 1</xm:f></x14:cfvo><x14:cfvo type="max"/></x14:iconSet></x14:cfRule>',
          'A1'
        )
      )
    ).toEqual([
      {
        type: 'iconSet',
        range: 'A1',
        iconSet: '3TrafficLights1',
        thresholds: [{ type: 'min' }, { type: 'percent', value: 1 }, { type: 'max' }],
        reverse: true,
      },
    ]);
  });
});

describe('Excel 2010 rules in a Workbook', () => {
  const formats: ConditionalFormat[] = [
    dataBar('A1:A3', { gradient: false, borderColor: '#1F4E79', axisPosition: 'middle' }),
    iconSet('A1:A3', { iconSet: '5Boxes', reverse: true }),
    iconSet('A1:A3', {
      iconSet: '3Arrows',
      icons: [
        { set: '3Stars', index: 2 },
        { set: '3Stars', index: 1 },
        { set: 'NoIcons', index: 0 },
      ],
    }),
  ];

  it('keeps them byte for byte through a round trip', () => {
    const once = write(formats);
    const twice = Workbook.fromBuffer(once, ALL_PARTS).toBuffer();
    expect(part(twice, 'xl/worksheets/sheet1.xml')).toBe(part(once, 'xl/worksheets/sheet1.xml'));
    expect(readBack(twice)).toEqual(readBack(once));
  });

  it('writes plain objects with Excel 2010 options added to it', () => {
    const workbook = Workbook.create(ALL_PARTS);
    workbook.addSheet('S', [[1], [2]]);
    workbook.addConditionalFormat('S', {
      type: 'dataBar',
      range: 'A1:A2',
      direction: 'rightToLeft',
    });
    workbook.addConditionalFormat('S', { type: 'iconSet', range: 'A1:A2', iconSet: '3Triangles' });
    expect(readBack(workbook.toBuffer())).toEqual([
      { type: 'dataBar', range: 'A1:A2', color: '#638EC6', direction: 'rightToLeft' },
      {
        type: 'iconSet',
        range: 'A1:A2',
        iconSet: '3Triangles',
        thresholds: [
          { type: 'percent', value: 0 },
          { type: 'percent', value: 33 },
          { type: 'percent', value: 67 },
        ],
      },
    ]);
  });

  it('moves them with inserted rows and drops rules it cannot write', () => {
    const workbook = Workbook.fromBuffer(write(formats), ALL_PARTS);
    workbook.insertRows('Sheet1', 0, 2);
    expect(readBack(workbook.toBuffer())?.map(format => format.range)).toEqual([
      'A3:A5',
      'A3:A5',
      'A3:A5',
    ]);
    const xml = strFromU8(unzipSync(workbook.toBuffer())['xl/worksheets/sheet1.xml']);
    expect(xml).toContain('<xm:sqref>A3:A5</xm:sqref>');
  });
});
