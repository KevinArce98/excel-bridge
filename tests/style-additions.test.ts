import { describe, expect, it } from 'vitest';
import {
  ExcelWriter,
  Workbook,
  createExcelWorkbookStream,
  parseExcel,
  streamToBuffer,
} from '../src';
import type { CellStyle, ExcelData } from '../src';
import { buildXlsx, SPREADSHEET_NS } from './helpers/xlsx';
import { part } from './helpers/read';

const write = (styles: Record<string, CellStyle>, data = [['a', 'b', 'c', 'd']]) =>
  new ExcelWriter().createWorkbookBuffer([{ data, styles } as ExcelData]);

const stylesXml = (style: CellStyle) => part(write({ '0-0': style }), 'xl/styles.xml');

const readStyle = (style: CellStyle) =>
  parseExcel(write({ '0-0': style })).sheets[0].styles?.['0-0'];

const DEFAULT_FONT = { fontSize: 11, fontName: 'Calibri' };

describe('font strike', () => {
  it('writes <strike/> after <i/> and reads it back', () => {
    expect(stylesXml({ italic: true, strike: true, underline: true })).toContain(
      '<i/>\n      <strike/>\n      <u/>'
    );
    expect(readStyle({ strike: true })).toEqual({ strike: true, ...DEFAULT_FONT });
  });
});

describe('alignment additions', () => {
  it.each([
    [45, '45', 45],
    [90, '90', 90],
    [-45, '135', -45],
    [-90, '180', -90],
    [255, '255', 255],
  ])('writes textRotation %d as %s', (degrees, code, readBack) => {
    expect(stylesXml({ textRotation: degrees })).toContain(`<alignment textRotation="${code}"/>`);
    expect(readStyle({ textRotation: degrees })).toEqual({
      ...DEFAULT_FONT,
      textRotation: readBack,
    });
  });

  it('writes nothing for a rotation of 0', () => {
    expect(stylesXml({ textRotation: 0 })).not.toContain('<alignment');
  });

  it.each([91, -91, 12.5, 256, 180])('rejects textRotation %d', degrees => {
    expect(() => write({ '0-0': { textRotation: degrees } })).toThrow(
      'must be a whole number from -90 to 90, or 255 for vertical text'
    );
  });

  it('writes indent and shrinkToFit in schema order', () => {
    expect(
      stylesXml({
        align: 'left',
        verticalAlign: 'middle',
        textRotation: 30,
        wrapText: true,
        indent: 3,
        shrinkToFit: true,
      })
    ).toContain(
      '<alignment horizontal="left" vertical="center" textRotation="30" wrapText="1" indent="3" shrinkToFit="1"/>'
    );
    expect(readStyle({ align: 'right', indent: 2, shrinkToFit: true })).toEqual({
      ...DEFAULT_FONT,
      align: 'right',
      indent: 2,
      shrinkToFit: true,
    });
  });

  it.each([-1, 251, 1.5])('rejects indent %d', indent => {
    expect(() => write({ '0-0': { indent } })).toThrow('Indent');
  });
});

describe('cell protection', () => {
  it('writes <protection> after <alignment> with applyProtection', () => {
    expect(stylesXml({ wrapText: true, locked: false, hidden: true })).toContain(
      'applyAlignment="1" applyProtection="1">\n      <alignment wrapText="1"/>\n      <protection locked="0" hidden="1"/>\n    </xf>'
    );
  });

  it('writes nothing for the defaults', () => {
    expect(stylesXml({ locked: true, hidden: false })).not.toContain('<protection');
  });

  it('reads locked and hidden back', () => {
    expect(readStyle({ locked: false })).toEqual({ ...DEFAULT_FONT, locked: false });
    expect(readStyle({ hidden: true })).toEqual({ ...DEFAULT_FONT, hidden: true });
  });

  it('keeps protection on a date cell', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      { data: [[new Date(2024, 0, 1)]], styles: { '0-0': { locked: false } } },
    ]);

    expect(parseExcel(bytes).sheets[0].styles?.['0-0']).toMatchObject({ locked: false });
  });
});

describe('diagonal borders', () => {
  it('writes the flags on <border> and the line in <diagonal>', () => {
    const xml = stylesXml({
      border: {
        diagonal: { style: 'thin', color: '#FF0000' },
        diagonalUp: true,
        diagonalDown: true,
      },
    });

    expect(xml).toContain(
      '<border diagonalUp="1" diagonalDown="1"><left/><right/><top/><bottom/>\n      <diagonal style="thin"><color rgb="FFFF0000"/></diagonal>\n    </border>'
    );
  });

  it('reads diagonal lines back with the sides', () => {
    expect(
      readStyle({ border: { top: 'medium', diagonal: 'dashed', diagonalDown: true } })?.border
    ).toEqual({ top: { style: 'medium' }, diagonal: { style: 'dashed' }, diagonalDown: true });
    expect(
      readStyle({
        border: {
          left: 'thin',
          right: 'thin',
          top: 'thin',
          bottom: 'thin',
          diagonal: 'thin',
          diagonalUp: true,
        },
      })?.border
    ).toEqual({
      left: { style: 'thin' },
      right: { style: 'thin' },
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      diagonal: { style: 'thin' },
      diagonalUp: true,
    });
  });

  it.each([[{ diagonal: 'thin' }], [{ diagonalUp: true }], [{ top: 'thin', diagonalDown: true }]])(
    'rejects %j',
    border => {
      expect(() => write({ '0-0': { border } as CellStyle })).toThrow(
        'A diagonal border needs both a diagonal line and diagonalUp or diagonalDown'
      );
    }
  );

  it('rejects an unknown diagonal line style', () => {
    expect(() =>
      write({ '0-0': { border: { diagonal: 'wavy', diagonalUp: true } } as unknown as CellStyle })
    ).toThrow('Invalid border style "wavy"');
  });

  it('ignores a diagonal line without flags in a foreign file', () => {
    const styles = `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="2"><border/><border><left style="thin"/><diagonal style="thin"/></border></borders><cellXfs count="2"><xf/><xf borderId="1"/></cellXfs></styleSheet>`;
    const bytes = buildXlsx(
      '<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData>',
      {},
      {
        styles,
      }
    );

    expect(parseExcel(bytes).sheets[0].styles?.['0-0']).toEqual({
      border: { left: { style: 'thin' } },
    });
  });
});

describe('rotation codes from foreign files', () => {
  it.each([
    ['30', 30],
    ['120', -30],
    ['255', 255],
    ['200', undefined],
    ['abc', undefined],
  ])('reads textRotation="%s"', (code, degrees) => {
    const styles = `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs count="2"><xf/><xf><alignment textRotation="${code}" indent="999"/></xf></cellXfs></styleSheet>`;
    const bytes = buildXlsx(
      '<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData>',
      {},
      {
        styles,
      }
    );

    expect(parseExcel(bytes).sheets[0].styles?.['0-0']?.textRotation).toBe(degrees);
  });
});

describe('style additions everywhere', () => {
  const style: CellStyle = {
    strike: true,
    textRotation: -30,
    indent: 1,
    align: 'left',
    shrinkToFit: true,
    locked: false,
    hidden: true,
    border: { diagonal: 'thin', diagonalUp: true },
  };

  it('keeps every addition through a Workbook round trip', () => {
    const workbook = Workbook.create();
    workbook.addSheet('S', [['x']]);
    workbook.setCellStyle('S', 0, 0, style);

    const loaded = Workbook.fromBuffer(workbook.toBuffer());

    expect(loaded.getCellStyle('S', 0, 0)).toEqual({
      ...DEFAULT_FONT,
      ...style,
      border: { diagonal: { style: 'thin' }, diagonalUp: true },
    });
  });

  it('writes the additions with the streaming writer', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([{ rows: [['x']], styles: { '0-0': style } }])
    );

    expect(parseExcel(bytes).sheets[0].styles?.['0-0']).toMatchObject({
      strike: true,
      textRotation: -30,
      locked: false,
      hidden: true,
    });
  });

  it('validates stream styles before the first chunk', async () => {
    const stream = createExcelWorkbookStream([
      { rows: [['x']], styles: { '0-0': { textRotation: 300 } } },
    ]);

    await expect(stream.next()).rejects.toThrow('Text rotation 300');
  });

  it('gives styles that differ only in an addition their own ids', () => {
    const bytes = write({ '0-0': { bold: true }, '0-1': { bold: true, strike: true } });
    const sheet = part(bytes, 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain('<c r="A1" s="1"');
    expect(sheet).toContain('<c r="B1" s="2"');
  });
});
