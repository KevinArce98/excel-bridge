import { describe, expect, it } from 'vitest';
import { ExcelWriter, Workbook, parseExcel } from '../src';
import type { ConditionalFormat } from '../src';
import { buildXlsx } from './helpers/xlsx';
import { part } from './helpers/read';

const write = (conditionalFormats: ConditionalFormat[]) =>
  new ExcelWriter().createWorkbookBuffer([{ data: [[1], [2], [3]], conditionalFormats }]);

const sheetXml = (formats: ConditionalFormat[]) => part(write(formats), 'xl/worksheets/sheet1.xml');

describe('data bars', () => {
  it('writes the 2007 rule with min and max by default', () => {
    expect(sheetXml([{ type: 'dataBar', range: 'A1:A3' }])).toContain(
      '<conditionalFormatting sqref="A1:A3">\n    <cfRule type="dataBar" priority="1">\n      <dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>\n    </cfRule>\n  </conditionalFormatting>'
    );
  });

  it('writes thresholds, colour and showValue', () => {
    expect(
      sheetXml([
        {
          type: 'dataBar',
          range: 'A1:A3',
          color: '#63BE7B',
          min: { type: 'num', value: 0 },
          max: { type: 'formula', value: '=MAX($B$1:$B$9)' },
          showValue: false,
        },
      ])
    ).toContain(
      '<dataBar showValue="0"><cfvo type="num" val="0"/><cfvo type="formula" val="MAX($B$1:$B$9)"/><color rgb="FF63BE7B"/></dataBar>'
    );
  });

  it('reads data bars back without the defaults', () => {
    const formats: ConditionalFormat[] = [
      { type: 'dataBar', range: 'A1:A3' },
      {
        type: 'dataBar',
        range: 'A1:A3',
        color: '#ff0000',
        min: { type: 'percentile', value: 10 },
        max: { type: 'percent', value: 90 },
        showValue: false,
      },
    ];

    expect(parseExcel(write(formats)).sheets[0].conditionalFormats).toEqual([
      { type: 'dataBar', range: 'A1:A3', color: '#638EC6' },
      {
        type: 'dataBar',
        range: 'A1:A3',
        color: '#FF0000',
        min: { type: 'percentile', value: 10 },
        max: { type: 'percent', value: 90 },
        showValue: false,
      },
    ]);
  });
});

describe('icon sets', () => {
  it.each([
    [
      '3Arrows',
      '<cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/>',
    ],
    [
      '4Rating',
      '<cfvo type="percent" val="0"/><cfvo type="percent" val="25"/><cfvo type="percent" val="50"/><cfvo type="percent" val="75"/>',
    ],
    [
      '5Quarters',
      '<cfvo type="percent" val="0"/><cfvo type="percent" val="20"/><cfvo type="percent" val="40"/><cfvo type="percent" val="60"/><cfvo type="percent" val="80"/>',
    ],
  ] as const)('spreads %s evenly by default', (iconSet, cfvos) => {
    expect(sheetXml([{ type: 'iconSet', range: 'A1:A3', iconSet }])).toContain(
      `<cfRule type="iconSet" priority="1">\n      <iconSet iconSet="${iconSet}">${cfvos}</iconSet>\n    </cfRule>`
    );
  });

  it('writes thresholds, reverse and showValue', () => {
    expect(
      sheetXml([
        {
          type: 'iconSet',
          range: 'A1:A3',
          iconSet: '3TrafficLights1',
          reverse: true,
          showValue: false,
          thresholds: [
            { type: 'min' },
            { type: 'num', value: 1.5 },
            { type: 'formula', value: '$B$1' },
          ],
        },
      ])
    ).toContain(
      '<iconSet iconSet="3TrafficLights1" reverse="1" showValue="0"><cfvo type="min"/><cfvo type="num" val="1.5"/><cfvo type="formula" val="$B$1"/></iconSet>'
    );
  });

  it('reads icon sets back', () => {
    const format: ConditionalFormat = {
      type: 'iconSet',
      range: 'A1:A3',
      iconSet: '4TrafficLights',
      reverse: true,
      showValue: false,
      thresholds: [
        { type: 'percent', value: 0 },
        { type: 'percentile', value: 25 },
        { type: 'num', value: '$C$1' },
        { type: 'max' },
      ],
    };

    expect(parseExcel(write([format])).sheets[0].conditionalFormats).toEqual([format]);
  });
});

describe('validation', () => {
  it.each([
    [
      { type: 'iconSet', range: 'A1', iconSet: '3Stars' },
      'Write the Excel 2010 options at A1 with iconSet()',
    ],
    [{ type: 'iconSet', range: 'A1', iconSet: '3Moons' }, 'Unknown icon set "3Moons" at A1'],
    [
      { type: 'iconSet', range: 'A1', iconSet: '3Arrows', thresholds: [{ type: 'min' }] },
      'Icon set 3Arrows at A1 needs 3 thresholds',
    ],
    [
      { type: 'dataBar', range: 'A1', min: { type: 'lowest' } },
      'Unknown threshold type "lowest" at A1',
    ],
    [
      {
        type: 'iconSet',
        range: 'A1',
        iconSet: '3Arrows',
        thresholds: [null, { type: 'min' }, { type: 'max' }],
      },
      'Unknown threshold type "undefined"',
    ],
    [
      { type: 'dataBar', range: 'A1', max: { type: 'num' } },
      'Threshold "num" at A1 needs a number or a formula',
    ],
    [{ type: 'dataBar', range: 'A1', max: { type: 'num', value: Infinity } }, 'needs a number'],
    [{ type: 'dataBar', range: 'A1', max: { type: 'formula', value: '' } }, 'needs a number'],
    [{ type: 'dataBar', range: 'A1', color: 'blue' }, 'Invalid colour "blue"'],
  ])('rejects %j', (format, message) => {
    expect(() => write([format as ConditionalFormat])).toThrow(message);
  });
});

describe('rules from other files', () => {
  const rule = (body: string) =>
    parseExcel(
      buildXlsx(
        `<sheetData/><conditionalFormatting sqref="A1:A9"><cfRule type="${body.startsWith('<dataBar') ? 'dataBar' : 'iconSet'}" priority="1">${body}</cfRule></conditionalFormatting>`
      )
    ).sheets[0].conditionalFormats;

  it('defaults a missing icon set name to 3TrafficLights1', () => {
    expect(
      rule(
        '<iconSet><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>'
      )
    ).toEqual([
      {
        type: 'iconSet',
        range: 'A1:A9',
        iconSet: '3TrafficLights1',
        thresholds: [
          { type: 'percent', value: 0 },
          { type: 'percent', value: 33 },
          { type: 'percent', value: 67 },
        ],
      },
    ]);
  });

  it.each([
    ['<iconSet iconSet="3Stars"><cfvo type="min"/><cfvo type="min"/><cfvo type="max"/></iconSet>'],
    ['<iconSet iconSet="3Arrows"><cfvo type="min"/><cfvo type="max"/></iconSet>'],
    ['<iconSet iconSet="3Arrows"><cfvo type="min"/><cfvo type="num"/><cfvo type="max"/></iconSet>'],
    [
      '<iconSet iconSet="3Arrows"><cfvo type="min"/><cfvo type="autoMin"/><cfvo type="max"/></iconSet>',
    ],
    ['<dataBar><cfvo type="min"/><cfvo type="max"/><color theme="4"/></dataBar>'],
    ['<dataBar><cfvo type="min"/><color rgb="FF638EC6"/></dataBar>'],
  ])('skips a rule it cannot write back: %s', body => {
    expect(rule(body)).toBeUndefined();
  });

  it('keeps a formula threshold that looks like a number as text', () => {
    expect(
      rule(
        '<dataBar showValue="false"><cfvo type="formula" val="10"/><cfvo type="num" val=" "/><color rgb="FF000000"/></dataBar>'
      )
    ).toEqual([
      {
        type: 'dataBar',
        range: 'A1:A9',
        color: '#000000',
        min: { type: 'formula', value: '10' },
        max: { type: 'num', value: ' ' },
        showValue: false,
      },
    ]);
  });
});

describe('data bars and icon sets in a Workbook', () => {
  it('keeps them through a round trip', () => {
    const formats: ConditionalFormat[] = [
      { type: 'dataBar', range: 'A1:A3', color: '#00B050', showValue: false },
      { type: 'iconSet', range: 'A1:A3', iconSet: '5Arrows', reverse: true },
    ];
    const once = write(formats);
    const twice = Workbook.fromBuffer(once).toBuffer();

    expect(parseExcel(twice).sheets[0].conditionalFormats).toEqual(
      parseExcel(once).sheets[0].conditionalFormats
    );
    expect(part(twice, 'xl/worksheets/sheet1.xml')).toBe(part(once, 'xl/worksheets/sheet1.xml'));
  });

  it('adds them with addConditionalFormat', () => {
    const workbook = Workbook.create();
    workbook.addSheet('S', [[1], [2]]);
    workbook.addConditionalFormat('S', { type: 'iconSet', range: 'A1:A2', iconSet: '3Flags' });

    expect(parseExcel(workbook.toBuffer()).sheets[0].conditionalFormats?.[0]).toMatchObject({
      type: 'iconSet',
      iconSet: '3Flags',
    });
  });
});
