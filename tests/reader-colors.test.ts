import { describe, expect, it } from 'vitest';
import { strToU8 } from 'fflate';
import { Workbook, parseExcel } from '../src';
import { withTint } from '../src/reader/colors';
import { part } from './helpers/read';
import { SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';

const OFFICE_THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="Office">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>
<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
</a:clrScheme></a:themeElements></a:theme>`;

const LIGHTER_80 = 0.7999816888943144;
const LIGHTER_60 = 0.5999938962981048;
const LIGHTER_40 = 0.3999755851924192;
const DARKER_25 = -0.249977111117893;
const DARKER_50 = -0.499984740745262;

const fontsXml = (colors: string[]) =>
  `<fonts count="${colors.length}">${colors
    .map(
      color =>
        `<font><sz val="11"/>${color}<name val="Calibri"/><family val="2"/><scheme val="minor"/></font>`
    )
    .join('')}</fonts>`;

const styles = (parts: {
  fonts?: string[];
  fills?: string[];
  borders?: string[];
  dxfs?: string;
  colors?: string;
}) => {
  const fonts = parts.fonts ?? ['<color theme="1"/>'];
  const fills = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
    ...(parts.fills ?? []),
  ];
  const borders = ['<border/>', ...(parts.borders ?? [])];
  const xfs = Math.max(fonts.length, fills.length, borders.length);
  return `<?xml version="1.0"?><styleSheet xmlns="${SPREADSHEET_NS}">${fontsXml(fonts)}<fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.map(border => (border.startsWith('<border') ? border : `<border>${border}</border>`)).join('')}</borders><cellXfs count="${xfs}">${Array.from(
    { length: xfs },
    (_, index) =>
      `<xf numFmtId="0" fontId="${Math.min(index, fonts.length - 1)}" fillId="${index < fills.length ? index : 0}" borderId="${index < borders.length ? index : 0}"/>`
  ).join('')}</cellXfs>${parts.dxfs ?? ''}${parts.colors ?? ''}</styleSheet>`;
};

const cellsRow = (count: number) =>
  `<sheetData><row r="1">${Array.from({ length: count }, (_, index) => `<c r="${String.fromCharCode(65 + index)}1" s="${index}"><v>1</v></c>`).join('')}</row></sheetData>`;

const read = (body: string, stylesXml: string, theme: string | null = OFFICE_THEME) =>
  parseExcel(
    buildXlsx(body, theme === null ? {} : { 'xl/theme/theme1.xml': strToU8(theme) }, {
      styles: stylesXml,
    })
  ).sheets[0];

const channels = (hex: string) => [1, 3, 5].map(at => parseInt(hex.slice(at, at + 2), 16));

describe('tint', () => {
  it.each<[string, number, string]>([
    ['000000', 0.5, '808080'],
    ['FFFFFF', -0.5, '808080'],
    ['FFFFFF', -1, '000000'],
    ['000000', 1, 'FFFFFF'],
    ['FF0000', -0.5, '800000'],
    ['FF0000', 0.5, 'FF8080'],
  ])('applies %s with tint %s on lightness', (hex, tint, expected) => {
    expect(withTint(hex, tint)).toBe(expected);
  });

  it.each<[string, number, string]>([
    ['4472C4', LIGHTER_80, 'D9E1F2'],
    ['4472C4', DARKER_25, '305496'],
    ['5B9BD5', LIGHTER_80, 'DDEBF7'],
    ['5B9BD5', LIGHTER_60, 'BDD7EE'],
    ['5B9BD5', LIGHTER_40, '9BC2E6'],
    ['5B9BD5', DARKER_50, '1F4E78'],
    ['ED7D31', LIGHTER_80, 'FCE4D6'],
    ['ED7D31', DARKER_25, 'C65911'],
    ['70AD47', LIGHTER_80, 'E2EFDA'],
    ['FFC000', LIGHTER_80, 'FFF2CC'],
    ['A5A5A5', LIGHTER_80, 'EDEDED'],
    ['44546A', DARKER_50, '222B35'],
    ['FFFFFF', -0.0499893185216834, 'F2F2F2'],
    ['FFFFFF', -0.1499984740745262, 'D9D9D9'],
    ['E7E6E6', -0.0999786370433668, 'D0CECE'],
    ['E7E6E6', -0.89999084444715716, '161616'],
  ])(
    'lands within two steps per channel of the palette Excel shows for %s at %s',
    (hex, tint, shown) => {
      const got = channels(`#${withTint(hex, tint)}`);
      channels(`#${shown}`).forEach((channel, index) =>
        expect(Math.abs(channel - got[index])).toBeLessThanOrEqual(2)
      );
    }
  );
});

describe('reading theme and indexed colours', () => {
  it('maps theme indexes in Excel order, with light 1 and dark 1 swapped from the theme file', () => {
    const fonts = Array.from({ length: 12 }, (_, index) => `<color theme="${index}"/>`);
    const sheet = read(cellsRow(12), styles({ fonts }));
    expect(Array.from({ length: 12 }, (_, index) => sheet.styles?.[`0-${index}`]?.color)).toEqual([
      '#FFFFFF',
      '#000000',
      '#E7E6E6',
      '#44546A',
      '#4472C4',
      '#ED7D31',
      '#A5A5A5',
      '#FFC000',
      '#5B9BD5',
      '#70AD47',
      '#0563C1',
      '#954F72',
    ]);
  });

  it('reads an Excel-style workbook: theme fonts, tinted fills and tinted borders', () => {
    const sheet = read(
      cellsRow(3),
      styles({
        fonts: [
          '<color theme="1"/>',
          '<color theme="0"/>',
          '<color theme="4" tint="-0.249977111117893"/>',
        ],
        fills: [
          `<fill><patternFill patternType="solid"><fgColor theme="4" tint="${LIGHTER_80}"/><bgColor indexed="64"/></patternFill></fill>`,
        ],
        borders: [
          '<left style="thin"><color indexed="64"/></left><right style="thin"><color theme="4"/></right><top style="medium"><color theme="5" tint="-0.499984740745262"/></top><bottom style="thin"><color auto="1"/></bottom>',
        ],
      })
    );
    expect(sheet.styles?.['0-0']).toEqual({ color: '#000000', fontSize: 11, fontName: 'Calibri' });
    expect(sheet.styles?.['0-1']?.color).toBe('#FFFFFF');
    expect(sheet.styles?.['0-2']?.color).toBe(`#${withTint('4472C4', DARKER_25)}`);
    expect(sheet.styles?.['0-2']?.background).toBe(`#${withTint('4472C4', LIGHTER_80)}`);
    expect(sheet.styles?.['0-1']?.border).toEqual({
      left: { style: 'thin' },
      right: { style: 'thin', color: '#4472C4' },
      top: { style: 'medium', color: `#${withTint('ED7D31', DARKER_50)}` },
      bottom: { style: 'thin' },
    });
  });

  it('applies a tint to RGB and indexed colours too', () => {
    const sheet = read(
      cellsRow(2),
      styles({ fonts: ['<color rgb="FFFF0000" tint="0.5"/>', '<color indexed="12" tint="-0.5"/>'] })
    );
    expect(sheet.styles?.['0-0']?.color).toBe('#FF8080');
    expect(sheet.styles?.['0-1']?.color).toBe('#000080');
  });

  it('uses the default 64-colour palette and the system colours 64 and 65', () => {
    const fonts = [2, 16, 30, 63, 64, 65].map(index => `<color indexed="${index}"/>`);
    const sheet = read(cellsRow(6), styles({ fonts }));
    expect(Array.from({ length: 6 }, (_, index) => sheet.styles?.[`0-${index}`]?.color)).toEqual([
      '#FF0000',
      '#800000',
      '#0066CC',
      '#333333',
      '#000000',
      '#FFFFFF',
    ]);
  });

  it('uses the indexedColors palette of the file over the default one', () => {
    const sheet = read(
      cellsRow(2),
      styles({
        fonts: ['<color indexed="1"/>', '<color indexed="5"/>'],
        colors:
          '<colors><indexedColors><rgbColor rgb="FF111111"/><rgbColor rgb="FF222222"/></indexedColors></colors>',
      })
    );
    expect(sheet.styles?.['0-0']?.color).toBe('#222222');
    expect(sheet.styles?.['0-1']?.color).toBe('#FFFF00');
  });

  it('resolves theme colours in conditional formats, colour scales and the tab colour', () => {
    const sheet = read(
      `<sheetPr><tabColor theme="5" tint="0.3999755851924192"/></sheetPr>${cellsRow(1)}<conditionalFormatting sqref="A1:A9"><cfRule type="expression" dxfId="0" priority="1"><formula>A1&gt;1</formula></cfRule><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color theme="4"/><color indexed="10"/></colorScale></cfRule></conditionalFormatting>`,
      styles({
        dxfs: '<dxfs count="1"><dxf><font><color theme="9"/></font><fill><patternFill><bgColor theme="7" tint="0.5999938962981048"/></patternFill></fill></dxf></dxfs>',
      })
    );
    expect(sheet.view?.tabColor).toBe(`#${withTint('ED7D31', LIGHTER_40)}`);
    expect(sheet.conditionalFormats).toEqual([
      {
        type: 'expression',
        range: 'A1:A9',
        formula: 'A1>1',
        style: { color: '#70AD47', background: `#${withTint('FFC000', LIGHTER_60)}` },
      },
      { type: 'colorScale', range: 'A1:A9', colors: ['#4472C4', '#FF0000'] },
    ]);
  });

  it('leaves theme colours unresolved without a usable theme part', () => {
    for (const theme of [null, '<a:theme', '<a:theme xmlns:a="x"><a:themeElements/></a:theme>']) {
      const sheet = read(
        cellsRow(1),
        styles({
          fonts: ['<color theme="4"/>'],
          borders: ['<left style="thin"><color theme="4"/></left>'],
        }),
        theme
      );
      expect(sheet.styles?.['0-0']).toEqual({ fontSize: 11, fontName: 'Calibri' });
    }
    const withBorder = read(
      cellsRow(2),
      styles({
        fonts: ['<color theme="4"/>'],
        borders: ['<left style="thin"><color theme="4"/></left>'],
      }),
      null
    );
    expect(withBorder.styles?.['0-1']?.border).toEqual({ left: { style: 'thin' } });
  });

  it('reads a theme colour that has no styles part behind it as nothing', () => {
    const sheet = parseExcel(
      buildXlsx(`<sheetPr><tabColor theme="4"/></sheetPr>${cellsRow(1)}`, {
        'xl/theme/theme1.xml': strToU8(OFFICE_THEME),
      })
    ).sheets[0];
    expect(sheet.view?.tabColor).toBe('#4472C4');
  });

  it('writes resolved theme colours as RGB through a Workbook round trip', () => {
    const bytes = buildXlsx(
      cellsRow(3),
      { 'xl/theme/theme1.xml': strToU8(OFFICE_THEME) },
      {
        styles: styles({
          fonts: ['<color theme="1"/>', '<color theme="4"/>'],
          fills: [
            `<fill><patternFill patternType="solid"><fgColor theme="5" tint="${LIGHTER_80}"/></patternFill></fill>`,
          ],
        }),
      }
    );
    const saved = Workbook.fromBuffer(bytes).toBuffer();
    const sheet = parseExcel(saved).sheets[0];
    expect(sheet.styles?.['0-1']?.color).toBe('#4472C4');
    expect(sheet.styles?.['0-0']?.color).toBe('#000000');
    expect(sheet.styles?.['0-2']?.background).toBe(`#${withTint('ED7D31', LIGHTER_80)}`);
    expect(part(saved, 'xl/styles.xml')).toContain(`rgb="FF${withTint('ED7D31', LIGHTER_80)}"`);
  });
});
