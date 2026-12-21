import { describe, expect, it } from 'vitest';
import {
  ExcelWriter,
  Workbook,
  calculateColumnWidths,
  createExcelWorkbookStream,
  parseExcel,
  streamSheetRows,
  streamToBuffer,
} from '../src';
import type { CellValue, RichTextCell, RichTextRun } from '../src';
import { buildXlsx, SPREADSHEET_NS } from './helpers/xlsx';
import { part } from './helpers/read';

const runs: RichTextRun[] = [
  { text: 'Bold ', bold: true },
  { text: 'red', color: '#C00000', strike: true },
  { text: ' Arial 14', fontName: 'Arial', fontSize: 14, italic: true, underline: true },
  { text: ' plain' },
];

const rich: RichTextCell = { richText: runs };

const write = (data: CellValue[][], sharedStrings = false) =>
  new ExcelWriter({ sharedStrings }).createWorkbookBuffer([{ data }]);

describe('rich text cells', () => {
  it('writes the runs inline with their fonts', () => {
    const sheet = part(write([[rich]]), 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain(
      '<c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t xml:space="preserve">Bold </t></r><r><rPr><strike/><color rgb="FFC00000"/></rPr><t>red</t></r><r><rPr><i/><u/><sz val="14"/><rFont val="Arial"/></rPr><t xml:space="preserve"> Arial 14</t></r><r><t xml:space="preserve"> plain</t></r></is></c>'
    );
  });

  it('writes the runs to the shared strings with sharedStrings: true', () => {
    const bytes = write(
      [
        [rich, 'plain', rich],
        ['plain', { richText: [{ text: 'other' }] }],
      ],
      true
    );
    const sheet = part(bytes, 'xl/worksheets/sheet1.xml');
    const strings = part(bytes, 'xl/sharedStrings.xml');

    expect(sheet).toContain('<c r="A1" t="s"><v>0</v></c>');
    expect(sheet).toContain('<c r="C1" t="s"><v>0</v></c>');
    expect(sheet).toContain('<c r="B2" t="s"><v>2</v></c>');
    expect(strings).toContain('count="3" uniqueCount="3"');
    expect(strings).toContain('<si><r><rPr><b/></rPr><t xml:space="preserve">Bold </t></r>');
    expect(strings).toContain('<si><r><t>other</t></r></si>');
  });

  it('reads the runs back and keeps value as the joined text', () => {
    for (const shared of [false, true]) {
      const cell = parseExcel(write([[rich, 'plain']], shared)).sheets[0].data[0];

      expect(cell[0]).toMatchObject({ type: 'string', value: 'Bold red Arial 14 plain' });
      expect(cell[0].type === 'string' && cell[0].richText).toEqual([
        { text: 'Bold ', bold: true },
        { text: 'red', color: '#C00000', strike: true },
        { text: ' Arial 14', italic: true, underline: true, fontSize: 14, fontName: 'Arial' },
        { text: ' plain' },
      ]);
      expect(cell[1]).not.toHaveProperty('richText');
    }
  });

  it('gives every cell its own copy of shared runs', () => {
    const row = parseExcel(write([[rich, rich]], true)).sheets[0].data[0];
    const [first, second] = row.map(cell => (cell.type === 'string' ? cell.richText : undefined));
    if (!first || !second) throw new Error('expected rich text');

    first[0].text = 'changed';

    expect(second[0].text).toBe('Bold ');
  });

  it('reads runs from files that turn properties off', () => {
    const bytes = buildXlsx(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b val="0"/><u val="none"/><sz val="x"/></rPr><t>a</t></r><r><rPr/><t>b</t></r></is></c></row></sheetData>'
    );
    const cell = parseExcel(bytes).sheets[0].data[0][0];

    expect(cell).toMatchObject({ value: 'ab', richText: [{ text: 'a' }, { text: 'b' }] });
  });

  it('keeps rich text through a Workbook round trip', () => {
    const workbook = Workbook.fromBuffer(write([[rich]]));

    expect(workbook.getCellValue('Sheet1', 0, 0)).toEqual({
      richText: [
        { text: 'Bold ', bold: true },
        { text: 'red', color: '#C00000', strike: true },
        { text: ' Arial 14', italic: true, underline: true, fontSize: 14, fontName: 'Arial' },
        { text: ' plain' },
      ],
    });
    const again = parseExcel(workbook.toBuffer()).sheets[0].data[0][0];
    expect(again.type === 'string' && again.richText?.length).toBe(4);
  });

  it('is written by the streaming writer', async () => {
    const bytes = await streamToBuffer(createExcelWorkbookStream([{ rows: [[rich]] }]));

    expect(part(bytes, 'xl/worksheets/sheet1.xml')).toContain('<is><r><rPr><b/></rPr>');
  });

  it('is read by streamSheetRows', async () => {
    const rows = [];
    for await (const row of streamSheetRows(write([[rich]], true))) rows.push(row);

    expect(rows[0].cells[0]).toMatchObject({ value: 'Bold red Arial 14 plain' });
    expect(rows[0].cells[0]).toHaveProperty('richText');
  });

  it('measures the joined text for column widths', () => {
    expect(calculateColumnWidths([[{ richText: [{ text: 'x'.repeat(20) }] }]])).toEqual(
      calculateColumnWidths([['x'.repeat(20)]])
    );
    expect(calculateColumnWidths([[{ richText: 'bad' } as unknown as CellValue]])).toEqual([8]);
  });

  it.each([
    [{ richText: [] }, 'needs at least one richText run'],
    [{ richText: 'text' }, 'needs at least one richText run'],
    [{ richText: [{ bold: true }] }, 'needs text'],
    [{ richText: [null] }, 'needs text'],
    [{ richText: [{ text: 'a', color: 'red' }] }, 'Invalid colour "red"'],
    [{ richText: [{ text: 'a', fontSize: 0 }] }, 'Font size 0 must be a number from 1 to 409'],
    [{ richText: [{ text: 'x'.repeat(32768) }] }, 'exceeds Excel limit'],
    [{ formula: 'A2', result: { richText: [{ text: 'a' }] } }, 'needs a string formula or text'],
  ])('rejects %j', (value, message) => {
    expect(() => write([[value as CellValue]])).toThrow(message);
    expect(() => write([[value as CellValue]], true)).toThrow(message);
  });

  it('escapes run text and fonts', () => {
    const sheet = part(
      write([[{ richText: [{ text: '<a & b>_x0041_\r', fontName: 'A "B"' }] }]]),
      'xl/worksheets/sheet1.xml'
    );

    expect(sheet).toContain(
      '<r><rPr><rFont val="A &quot;B&quot;"/></rPr><t xml:space="preserve">&lt;a &amp; b&gt;_x005F_x0041__x000D_</t></r>'
    );
    expect(
      parseExcel(write([[{ richText: [{ text: '_x0041_\r' }] }]])).sheets[0].data[0][0]
    ).toMatchObject({
      value: '_x0041_\r',
    });
  });

  it('reads rich shared strings from files with phonetic runs', () => {
    const bytes = buildXlsx(
      '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>',
      {
        'xl/sharedStrings.xml': new TextEncoder().encode(
          `<sst xmlns="${SPREADSHEET_NS}"><si><r><rPr><b/><color rgb="FF00FF00"/></rPr><t>x</t></r><rPh sb="0" eb="1"><t>y</t></rPh></si></sst>`
        ),
      }
    );

    expect(parseExcel(bytes).sheets[0].data[0][0]).toMatchObject({
      value: 'x',
      richText: [{ text: 'x', bold: true, color: '#00FF00' }],
    });
  });
});
