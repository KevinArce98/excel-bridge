import { describe, expect, it } from 'vitest';
import * as XLSX from '@e965/xlsx';
import { ExcelReader, Workbook, formatCellValue } from '../src';
import { SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';

const PARITY_FORMATS = [
  'General',
  '0',
  '0.0',
  '0.00',
  '0.000',
  '#,##0',
  '#,##0.00',
  '#,##0.000',
  '0%',
  '0.0%',
  '0.00%',
  '0.00E+00',
  '0.000E+00',
  '# ?/?',
  '# ??/??',
  '# ???/???',
  '?/?',
  '??/??',
  '#,##0 ;(#,##0)',
  '#,##0 ;[Red](#,##0)',
  '#,##0.00;(#,##0.00)',
  '#,##0.00;[Red](#,##0.00)',
  '"$"#,##0.00',
  '$#,##0.00',
  '$#,##0',
  '#,##0.00 "€"',
  '[$€-x-euro]#,##0.00',
  '[$£-809]#,##0.00',
  '[$$-409]#,##0.00',
  '#,##0,"K"',
  '0.0#',
  '0.00##',
  '#.##',
  '00000',
  '000000',
  '#,##0;-#,##0;"zero"',
  '0;-0;0',
  '0;;0',
  ';;;',
  '[Red]0.00;[Blue]-0.00',
  '[Green]#,##0;[Red]-#,##0',
  '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  '0 "units"',
  '"Total: "0.00',
  '@',
  '"Name: "@',
  '0;-0;0;@',
  '0.00;@',
  '[>=100]"big "0;[<0]"neg "0;"small "0',
  '[=1]"one";[=2]"two";"other"',
  '0.00_);(0.00)',
  '#,##0_);[Red](#,##0)',
  '0\\%',
  '0 \\k\\g',
  '[Red]General',
  'm/d/yy',
  'd-mmm-yy',
  'd-mmm',
  'mmm-yy',
  'h:mm AM/PM',
  'h:mm:ss AM/PM',
  'h:mm',
  'h:mm:ss',
  'm/d/yy h:mm',
  'mm:ss',
  '[h]:mm:ss',
  'mmss.0',
  'yyyy-mm-dd',
  'yyyy-mm-dd hh:mm:ss',
  'dddd, mmmm dd, yyyy',
  'ddd mmm d yyyy',
  'mmmmm',
  'hh:mm:ss.000',
  'h:mm:ss.0',
  '[mm]:ss',
  '[ss]',
  '[hh]:mm',
  'yy',
  'yyyy',
  'm',
  'mm',
  'd',
  'dd',
  'h:m',
  'mm/dd/yyyy hh:mm',
  'e',
  'yyyy"年"m"月"d"日"',
  'd/m/yyyy',
  '[$-409]mmmm d, yyyy',
  '[$-F800]dddd\\, mmmm dd\\, yyyy',
  'h A/P',
  '[Red]yyyy-mm-dd',
  '"上午/下午 "hh"時"mm"分"ss"秒 "',
];

const PARITY_VALUES = [
  0,
  1,
  -1,
  0.5,
  1.5,
  2.5,
  12,
  60,
  366,
  123.456,
  -123.456,
  1234.5678,
  -1234.5678,
  1234567.891,
  0.001234,
  0.25,
  0.3333333,
  1e-7,
  123456789012,
  0.999,
  9.99999,
  45306.572916666664,
  45351.25,
  'text',
  true,
  false,
];

describe('formatCellValue against SheetJS SSF 0.20.3', () => {
  it.each(PARITY_FORMATS)('renders %s like SSF.format', format => {
    for (const value of PARITY_VALUES) {
      expect([format, value, formatCellValue(value, format)]).toEqual([
        format,
        value,
        XLSX.SSF.format(format, value),
      ]);
    }
  });

  it('renders every built-in and implied number format id like SSF.format', () => {
    for (let id = 0; id < 90; id++) {
      for (const value of [1234.25, -1234.25, 0, 45306.25, 'txt']) {
        expect([id, value, formatCellValue(value, id)]).toEqual([
          id,
          value,
          XLSX.SSF.format(id, value),
        ]);
      }
    }
  });

  it('renders General like SSF.format across magnitudes', () => {
    const values = [
      12345678901.5,
      -12345678901.5,
      123456789012345678,
      -1e-11,
      1e-20,
      1e-300,
      1e300,
      0.1234567890123,
      -0.00001234,
      2 ** 31,
      -(2 ** 31),
      99999999999.5,
      1234567.891234,
      -1234567.891234,
      0.000099999,
      9.99999999999e-5,
      4.2e-7,
    ];
    for (const value of values) {
      expect([value, formatCellValue(value)]).toEqual([value, XLSX.SSF.format('General', value)]);
    }
  });

  it.each([
    ['##0.0E+0', [0, 1, 12345, 0.0001, -12345]],
    ['# ?/2', [1.5, 2.75, -1.5]],
    ['# ?/4', [1.25, 0.75]],
    ['# ??/16', [3.0625]],
    ['0.0,,"M"', [1234567, 0, 98765432]],
  ] as const)('renders %s like SSF.format away from its known differences', (format, values) => {
    for (const value of values) {
      expect(formatCellValue(value, format)).toBe(XLSX.SSF.format(format, value));
    }
  });
});

describe('formatCellValue Excel semantics', () => {
  it.each([
    ['#,##0.00', 1234.5, '1,234.50'],
    ['#,##0', 1234567, '1,234,567'],
    ['0%', 0.25, '25%'],
    ['0.00E+00', 12345, '1.23E+04'],
    ['0.00E+00', 0.000123, '1.23E-04'],
    ['# ?/?', 1.5, '1 1/2'],
    ['# ??/??', 0.3333333, '  1/3 '],
    ['yyyy-mm-dd', 45306, '2024-01-15'],
    ['h:mm AM/PM', 0.75, '6:00 PM'],
    ['[h]:mm:ss', 1.5, '36:00:00'],
    ['General', 1234567890123, '1.23457E+12'],
    ['General', 0.1 + 0.2, '0.3'],
    ['General', -0.000012345, '-0.000012345'],
    ['General', 0.0000000012345, '1.2345E-09'],
    ['"$"#,##0.00_);[Red]\\("$"#,##0.00\\)', -5, '($5.00)'],
    ['"$"#,##0.00_);[Red]\\("$"#,##0.00\\)', 5, '$5.00 '],
    ['0.0,,"M"', 12345678, '12.3M'],
    ['#,##0,', 1234567, '1,235'],
    ['000-00-0000', 123456789, '123-45-6789'],
    ['(###) ###-####', 5551234567, '(555) 123-4567'],
    ['0.00;-0.00;"zero";"text: "@', 'abc', 'text: abc'],
    ['[Blue][>=100]0;[Red][<0]0;0', 150, '150'],
    ['yyyy-mm-dd hh:mm:ss.00', 45306.5000001, '2024-01-15 12:00:00.01'],
    ['d-mmm-yy', 60, '29-Feb-00'],
    ['dddd', 1, 'Sunday'],
    ['ddd', 59, 'Tue'],
    ['h:mm', 0.999999, '0:00'],
    ['[mm]', 1.5, '2160'],
  ])('renders %s for %s as %j', (format, value, expected) => {
    expect(formatCellValue(value, format)).toBe(expected);
  });

  it.each([
    ['#,##0.00', 2.675, '2.68', '2.67'],
    ['0', -1234.5, '-1235', '-1234'],
    ['0.00', -0.001, '-0.00', '0.00'],
    ['[$-409]0.00', 5, '5.00', '$5.00'],
    ['000-00-0000', 123456789012, '123456-78-9012', '456-78-9012'],
    ['000-00-0000', -1, '-000-00-0001', '000-00-0001'],
    ['00.00E+00', 12345, '12.35E+03', '1.23E+04'],
    ['0.00E-00', 1, '1.00E00', '1.00E0'],
    ['#0.0E+0', 1234.5678, '12.3E+2', '12.3E+1'],
    ['##0.0E+0', 9.99999, '10.0E+0', '1.0E-2'],
    ['h:mm am/pm', 0.75, '6:00 pm', '6:00 PM'],
    ['h:mm AM/PM', 45306.999999, '12:00 AM', '12:00 PM'],
    ['0.00*-', 5, '5.00', '5.00-'],
    ['#.##', -0.5, '-.5', '-0.5'],
    ['# ?/4', 0, '0    ', '    '],
    ['0.0,,"M"', -1, '-0.0M', '0.0M'],
  ])('deliberately differs from SSF for %s with %s', (format, value, excel, ssf) => {
    expect(formatCellValue(value, format)).toBe(excel);
    expect(XLSX.SSF.format(format, value)).toBe(ssf);
  });

  it('renders formats SSF rejects', () => {
    expect(formatCellValue(45306, 'dd.mm.yyyy')).toBe('15.01.2024');
    expect(() => XLSX.SSF.format('dd.mm.yyyy', 45306)).toThrow();
    expect(formatCellValue(1.5, '0 ?/?')).toBe('1 1/2');
    expect(formatCellValue(0, '#/#')).toBe('0/1');
  });

  it('shows the absolute value in General sections of a multi-section format', () => {
    expect(formatCellValue(-5, '0.00;General')).toBe('5');
    expect(formatCellValue(-5, 'General;"minus "General')).toBe('-5');
    expect(formatCellValue(-5, '0;"minus "General')).toBe('minus 5');
    expect(formatCellValue(5, '"#"@ 0')).toBe('5');
  });
});

describe('formatCellValue inputs', () => {
  it('returns an empty string for null, undefined and empty text', () => {
    expect(formatCellValue(null, '0.00')).toBe('');
    expect(formatCellValue(undefined)).toBe('');
    expect(formatCellValue('', '@')).toBe('');
  });

  it('renders Date values as local wall-clock times', () => {
    expect(formatCellValue(new Date(2024, 0, 15, 13, 45), 'yyyy-mm-dd hh:mm')).toBe(
      '2024-01-15 13:45'
    );
    expect(formatCellValue(new Date(2024, 0, 15))).toBe('1/15/24');
    expect(formatCellValue(new Date(2024, 0, 15), 'General')).toBe('1/15/24');
    expect(formatCellValue(new Date(2024, 0, 15), '0.00')).toBe('45306.00');
    expect(formatCellValue(new Date(NaN), 'yyyy')).toBe('');
  });

  it('reads serials in the 1904 date system', () => {
    expect(formatCellValue(0, 'yyyy-mm-dd', { date1904: true })).toBe('1904-01-01');
    expect(formatCellValue(new Date(2024, 0, 15), 'yyyy-mm-dd', { date1904: true })).toBe(
      '2024-01-15'
    );
    expect(formatCellValue(1.5, '[h]:mm', { date1904: true })).toBe('36:00');
  });

  it('renders booleans as TRUE and FALSE, through the text section', () => {
    expect(formatCellValue(true)).toBe('TRUE');
    expect(formatCellValue(false, '0.00')).toBe('FALSE');
    expect(formatCellValue(true, '"value: "@')).toBe('value: TRUE');
    expect(formatCellValue(true, ';;;')).toBe('');
  });

  it('leaves text alone unless the format has a text section', () => {
    expect(formatCellValue('abc', '0.00')).toBe('abc');
    expect(formatCellValue('abc', '0;0;0;"fixed"')).toBe('fixed');
    expect(formatCellValue('x', '"a"@"b"')).toBe('axb');
    expect(formatCellValue('x', '0.00;0;0')).toBe('x');
  });

  it('reports NaN and infinities the way Excel shows them', () => {
    expect(formatCellValue(NaN)).toBe('#NUM!');
    expect(formatCellValue(Infinity)).toBe('#DIV/0!');
    expect(formatCellValue(NaN, '0.00')).toBe('#NUM!');
    expect(formatCellValue(-Infinity, '0.00')).toBe('#DIV/0!');
  });

  it('resolves built-in ids, aliases and implied formats', () => {
    expect(formatCellValue(0.25, 9)).toBe('25%');
    expect(formatCellValue(1234.5, 5)).toBe('1,235 ');
    expect(formatCellValue(-1234.5, 63)).toBe('($1,235)');
    expect(formatCellValue(45306, 14)).toBe('1/15/24');
    expect(formatCellValue(12.5, 999)).toBe('12.5');
    expect(formatCellValue(12.5, '')).toBe('12.5');
    expect(formatCellValue(0.5, 56)).toBe('上午/下午 12時00分00秒 ');
  });

  it('chooses sections by sign and by condition', () => {
    const format = '[>=100]"big "0;[<0]"neg "0;"small "0';
    expect(formatCellValue(150, format)).toBe('big 150');
    expect(formatCellValue(-5, format)).toBe('neg 5');
    expect(formatCellValue(50, format)).toBe('small 50');
    expect(formatCellValue(50, '[>=100]0;0.00')).toBe('50.00');
    expect(formatCellValue(5, '[=5]"five";[<>5]"other"')).toBe('five');
    expect(formatCellValue(4, '[=5]"five";[<>5]"other"')).toBe('other');
    expect(formatCellValue(4, '[<=4]"low";"high"')).toBe('low');
    expect(formatCellValue(5, '[<5]"low";"high"')).toBe('high');
    expect(formatCellValue(5, '[>4]"high";"low"')).toBe('high');
    expect(formatCellValue(-1, 'yyyy;"before 1900"')).toBe('before 1900');
    expect(formatCellValue(-1, 'yyyy')).toBe('');
    expect(formatCellValue(3_000_000, 'yyyy')).toBe('');
    expect(formatCellValue(1, '0;0;0;@;0')).toBe('1');
  });

  it('renders date tokens, elapsed time and fractional seconds', () => {
    expect(formatCellValue(45306.5, 'yyyy mmmm d dddd hh:mm:ss AM/PM')).toBe(
      '2024 January 15 Monday 12:00:00 PM'
    );
    expect(formatCellValue(45306.25, 'yy-m-d h:m:s')).toBe('24-1-15 6:0:0');
    expect(formatCellValue(45306.5, 'yyy mmmmmm bb bbbb g')).toBe('2024 January 67 2567 ');
    expect(formatCellValue(1.0000057870370371, '[s].000 [ss]')).toBe('86400.500 86400');
    expect(formatCellValue(0.5, 'hhh:mm')).toBe('12:00');
    expect(formatCellValue(0.5, 'h:mm B2yyyy')).toBe('12:00 1900');
    expect(formatCellValue(45306.5, 'yyyy 0.0 , % 1/ ? General')).toBe('2024 0.0 , % 1/ ? 45306.5');
    expect(formatCellValue(45306.5, 'yyyy @;0')).toBe('2024 ');
  });

  it('keeps literal text, escapes and padding', () => {
    expect(formatCellValue(5, '\\$0_)')).toBe('$5 ');
    expect(formatCellValue(5, '0"')).toBe('5');
    expect(formatCellValue(5, '0[Red')).toBe('5');
    expect(formatCellValue(1234, ',0')).toBe(',1234');
    expect(formatCellValue(1, '0\\')).toBe('1');
  });

  it('caches parsed formats without growing without bound', () => {
    for (let index = 0; index < 600; index++) {
      expect(formatCellValue(index, `0"${index}"`)).toBe(`${index}${index}`);
    }
    expect(formatCellValue(7, '0"7"')).toBe('77');
  });
});

describe('built-in number formats in the reader', () => {
  const styles = `<?xml version="1.0"?><styleSheet xmlns="${SPREADSHEET_NS}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="10" fontId="0" fillId="0" borderId="0"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`;
  const bytes = () =>
    buildXlsx(
      '<sheetData><row r="1"><c r="A1" s="1"><v>0.125</v></c><c r="B1" s="2"><v>1234.5</v></c><c r="C1" s="3" t="inlineStr"><is><t>007</t></is></c><c r="D1" s="4"><v>45306</v></c><c r="E1" s="0"><v>2</v></c></row></sheetData>',
      {},
      { styles }
    );

  it('reads them as format codes and keeps them through a Workbook round trip', () => {
    const sheet = new ExcelReader().parseFromBuffer(bytes()).sheets[0];
    expect(sheet.styles).toEqual({
      '0-0': { numberFormat: '0.00%' },
      '0-1': { numberFormat: '#,##0.00' },
      '0-2': { numberFormat: '@' },
    });
    expect(sheet.data[0][3].type).toBe('date');
    const again = new ExcelReader().parseFromBuffer(Workbook.fromBuffer(bytes()).toBuffer())
      .sheets[0];
    expect(again.styles?.['0-0']?.numberFormat).toBe('0.00%');
    expect(
      sheet.data[0].map((cell, column) =>
        cell.type === 'empty' || cell.type === 'error'
          ? ''
          : formatCellValue(cell.value, sheet.styles?.[`0-${column}`]?.numberFormat)
      )
    ).toEqual(['12.50%', '1,234.50', '007', '1/15/24', '2']);
  });
});
