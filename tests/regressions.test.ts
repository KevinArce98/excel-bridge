import { describe, it, expect } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import {
  ExcelWriter,
  Workbook,
  dataValidation,
  dateToExcelSerial,
  excelSerialToDate,
  parseExcel,
} from '../src';
import { REL_NS, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';
import { cellAt, dateOf, part, readFirstSheet } from './helpers/read';

const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const writeOne = (sheet: Record<string, unknown>): Uint8Array =>
  new ExcelWriter().createWorkbookBuffer([{ data: [['x']], ...sheet }]);

const twoSheetWorkbook = (workbookXml: string, sheetTargets: Record<string, string>) =>
  zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'
    ),
    '_rels/.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="${REL_NS}"/>`),
    'xl/workbook.xml': strToU8(workbookXml),
    'xl/_rels/workbook.xml.rels': strToU8(
      `<?xml version="1.0"?><Relationships xmlns="${REL_NS}">${Object.entries(sheetTargets)
        .map(([id, target]) => `<Relationship Id="${id}" Type="worksheet" Target="${target}"/>`)
        .join('')}</Relationships>`
    ),
    'xl/worksheets/first.xml': strToU8(
      `<?xml version="1.0"?><worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><v>111</v></c></row></sheetData></worksheet>`
    ),
    'xl/sheets/second.xml': strToU8(
      `<?xml version="1.0"?><worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><v>222</v></c></row></sheetData></worksheet>`
    ),
  });

describe('date serials', () => {
  it('reads back every second of a day exactly', () => {
    const rows = Array.from({ length: 86_400 }, (_, second) => [
      new Date(2024, 0, 15, 0, 0, second),
    ]);
    const sheet = readFirstSheet(new ExcelWriter().createWorkbookBuffer([{ data: rows }]));

    const mismatches = sheet.data.filter(
      (row, index) => dateOf(row[0]).getTime() !== rows[index][0].getTime()
    );
    expect(mismatches).toHaveLength(0);
  });

  it('matches Excel serials before 1 March 1900', () => {
    expect(dateToExcelSerial(new Date(1900, 0, 1))).toBe(1);
    expect(dateToExcelSerial(new Date(1900, 1, 28))).toBe(59);
    expect(dateToExcelSerial(new Date(1900, 2, 1))).toBe(61);
    expect(excelSerialToDate(1)).toEqual(new Date(1900, 0, 1));
    expect(excelSerialToDate(59)).toEqual(new Date(1900, 1, 28));
    expect(excelSerialToDate(61)).toEqual(new Date(1900, 2, 1));
    expect(excelSerialToDate(0.5)).toEqual(new Date(1899, 11, 30, 12));
  });
});

describe('reading packages', () => {
  it('maps sheets through a relationship prefix other than r:', () => {
    const workbook = twoSheetWorkbook(
      `<?xml version="1.0"?><workbook xmlns="${SPREADSHEET_NS}" xmlns:rel="${OFFICE_REL_NS}"><sheets><sheet name="First" sheetId="2" rel:id="rIdA"/><sheet name="Second" sheetId="1" rel:id="rIdB"/></sheets></workbook>`,
      { rIdA: 'worksheets/first.xml', rIdB: '/xl/sheets/second.xml' }
    );

    const sheets = parseExcel(workbook).sheets;
    expect(sheets.map(sheet => [sheet.name, cellAt(sheet, 'A1')?.value])).toEqual([
      ['First', 111],
      ['Second', 222],
    ]);
  });

  it('resolves relative targets that leave the xl folder', () => {
    const workbook = twoSheetWorkbook(
      `<?xml version="1.0"?><workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Only" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      { rId1: './sheets/../sheets/second.xml' }
    );

    expect(cellAt(parseExcel(workbook).sheets[0], 'A1')?.value).toBe(222);
  });

  it('does not resolve a relationship id named like an Object property', () => {
    const workbook = twoSheetWorkbook(
      `<?xml version="1.0"?><workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Only" sheetId="1" r:id="constructor"/></sheets></workbook>`,
      { rId1: 'worksheets/first.xml' }
    );

    expect(() => parseExcel(workbook)).toThrow(/Invalid Excel file structure/);
  });

  it('accepts an ArrayBuffer', () => {
    const bytes = writeOne({});
    const copy = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);

    expect(cellAt(parseExcel(copy).sheets[0], 'A1')?.value).toBe('x');
    expect(Workbook.fromBuffer(copy).getCellValue('Sheet1', 0, 0)).toBe('x');
  });

  it('names the type problem for other inputs', () => {
    expect(() => parseExcel('not bytes' as never)).toThrow(/Uint8Array or an ArrayBuffer/);
  });
});

describe('reading cells', () => {
  it('reads lowercase references in the right column', () => {
    const sheet = readFirstSheet(
      buildXlsx('<sheetData><row r="1"><c r="b1"><v>5</v></c></row></sheetData>')
    );

    expect(cellAt(sheet, 'B1')?.value).toBe(5);
  });

  it('reads a value element that carries attributes', () => {
    const sheet = readFirstSheet(
      buildXlsx(
        '<sheetData><row r="1"><c r="A1"><v xml:space="preserve">5</v></c></row></sheetData>'
      )
    );

    expect(cellAt(sheet, 'A1')).toMatchObject({ type: 'number', value: 5 });
  });

  it('does not read a number out of trailing text', () => {
    const sheet = readFirstSheet(
      buildXlsx('<sheetData><row r="1"><c r="A1"><v>12abc</v></c></row></sheetData>')
    );

    expect(cellAt(sheet, 'A1')).toMatchObject({ type: 'error', value: '#NUM!' });
  });

  it('reads font toggles that are switched off', () => {
    const styles = `<?xml version="1.0"?><styleSheet xmlns="${SPREADSHEET_NS}"><fonts count="2"><font/><font><b val="0"/><i val="false"/><u val="none"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellXfs></styleSheet>`;
    const sheet = readFirstSheet(
      buildXlsx(
        '<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData>',
        {},
        { styles }
      )
    );

    expect(sheet.styles?.['0-0']).not.toMatchObject({ bold: true });
    expect(sheet.styles?.['0-0']).not.toMatchObject({ italic: true });
    expect(sheet.styles?.['0-0']).not.toMatchObject({ underline: true });
  });

  it('round-trips a carriage return', () => {
    const sheet = readFirstSheet(
      new ExcelWriter().createWorkbookBuffer([{ data: [['a\rb', 'a\r\nb']] }])
    );

    expect(sheet.data[0].map(cell => cell.value)).toEqual(['a\rb', 'a\r\nb']);
  });
});

describe('cellValue rules', () => {
  const rule = (value: unknown) => ({
    conditionalFormats: [
      { type: 'cellValue', range: 'A1', operator: 'equal', value, style: { bold: true } },
    ],
  });

  it('doubles quotes inside a text operand and reads them back', () => {
    const bytes = writeOne(rule('say "hi"'));

    expect(part(bytes, 'xl/worksheets/sheet1.xml')).toContain(
      '<formula>&quot;say ""hi""&quot;</formula>'
    );
    expect(readFirstSheet(bytes).conditionalFormats?.[0]).toMatchObject({ value: 'say "hi"' });
  });

  it('keeps a formula operand as a formula through a Workbook round trip', () => {
    const original = buildXlsx(
      '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>$B$1</formula></cfRule></conditionalFormatting>'
    );

    expect(readFirstSheet(original).conditionalFormats?.[0]).toMatchObject({
      value: { formula: '$B$1' },
    });
    const saved = Workbook.fromBuffer(original).toBuffer();
    expect(part(saved, 'xl/worksheets/sheet1.xml')).toContain('<formula>$B$1</formula>');
  });
});

describe('writer input checks', () => {
  it('writes control characters out of font names and number formats', () => {
    const styles = part(
      writeOne({ styles: { '0-0': { fontName: 'Ar\u0001ial', numberFormat: '0\u0002.00' } } }),
      'xl/styles.xml'
    );

    expect(styles).not.toMatch(/[\u0001\u0002]/);
    expect(styles).toContain('<name val="Arial"/>');
  });

  it.each([
    ['a width that is not a number', { options: { columnWidths: [Number.NaN] } }],
    ['a negative width', { options: { columnWidths: [-5] } }],
    ['a width over 255', { options: { columnWidths: [9999] } }],
    ['a fractional freeze row', { options: { freezePane: { row: 1.5 } } }],
    ['a negative freeze column', { options: { freezePane: { col: -1 } } }],
    ['an invalid merge range', { mergeCells: ['nope'] }],
    ['a merge range outside the grid', { mergeCells: ['A1:A99999999'] }],
    ['overlapping merge ranges', { mergeCells: ['A1:B2', 'B2:C3'] }],
  ])('rejects %s', (_, sheet) => {
    expect(() => writeOne(sheet)).toThrow(expect.objectContaining({ code: 'INVALID_INPUT' }));
  });

  it('skips missing widths', () => {
    const xml = part(
      writeOne({ options: { columnWidths: [10, undefined, 12] } }),
      'xl/worksheets/sheet1.xml'
    );

    expect(xml).not.toContain('undefined');
    expect(xml).toContain('<col min="3" max="3" width="12" customWidth="1"/>');
  });

  it('rejects fractional and named row indexes', () => {
    const workbook = Workbook.create();
    workbook.addSheet('S', [['x']]);

    expect(() => workbook.setCellValue('S', 2.5, 0, 1)).toThrow(/whole number|exceeds/);
    expect(() => workbook.setCellStyle('S', 0, 1.5, { bold: true })).toThrow(
      /whole number|exceeds/
    );

    const data: unknown[][] = [['x']];
    (data as unknown as Record<string, unknown>).foo = [2];
    expect(() => writeOne({ data })).toThrow(/Row index NaN/);
  });

  it('writes one <col> for a full-width column range after a round trip', () => {
    const original = buildXlsx(
      '<cols><col min="1" max="16384" width="12" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'
    );
    const xml = part(Workbook.fromBuffer(original).toBuffer(), 'xl/worksheets/sheet1.xml');

    expect(xml).toContain('<col min="1" max="16384" width="12" customWidth="1"/>');
    expect(xml.match(/<col /g)).toHaveLength(1);
  });
});

describe('list validations', () => {
  it('rejects an option that contains a comma', () => {
    expect(() => dataValidation.list('A1', ['a,b', 'c'])).toThrow(/comma/);
  });

  it('rejects options longer than 255 characters in total', () => {
    const options = Array.from({ length: 60 }, (_, index) => `Option ${index}`);

    expect(() => dataValidation.list('A1', options)).toThrow(/255/);
  });
});
