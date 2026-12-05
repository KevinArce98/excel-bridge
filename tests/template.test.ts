import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import { ExcelBridgeError, fillTemplate, parseExcel, patchWorkbook } from '../src';
import { DATE_STYLES, REL_NS, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';
import { calendarDay, cellAt, dateOf, fixture } from './helpers/read';

const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SHEET1 = 'xl/worksheets/sheet1.xml';

const withEntries = (bytes: Uint8Array, changes: Record<string, string | Uint8Array>) => {
  const entries = unzipSync(bytes);
  for (const [path, content] of Object.entries(changes)) {
    entries[path] = typeof content === 'string' ? strToU8(content) : content;
  }
  return zipSync(entries);
};

const text = (bytes: Uint8Array, path: string) => strFromU8(unzipSync(bytes)[path]);

const sheetData = (bytes: Uint8Array) =>
  /<sheetData>[\s\S]*<\/sheetData>/.exec(text(bytes, SHEET1))?.[0];

const changedEntries = (before: Uint8Array, after: Uint8Array) => {
  const original = unzipSync(before);
  const result = unzipSync(after);
  const names = new Set([...Object.keys(original), ...Object.keys(result)]);
  return [...names]
    .filter(name => {
      const a = original[name];
      const b = result[name];
      return !a || !b || a.length !== b.length || a.some((byte, index) => byte !== b[index]);
    })
    .sort();
};

const expectWellFormed = (bytes: Uint8Array) => {
  const entries = unzipSync(bytes);
  for (const [path, content] of Object.entries(entries)) {
    if (/\.(xml|rels)$/.test(path))
      expect(XMLValidator.validate(strFromU8(content)), path).toBe(true);
  }
};

const placeholderReport = () => {
  const original = fixture('exceljs-report.xlsx');
  const sharedStrings = text(original, 'xl/sharedStrings.xml')
    .replace('<t>Revenue</t>', '<t>{{amount}}</t>')
    .replace('<t>North</t>', '<t>{{ region }}</t>')
    .replace('<t>Footnote</t>', '<t>Prepared by {{author}} &amp; {{unknown}}</t>');
  return withEntries(original, { 'xl/sharedStrings.xml': sharedStrings });
};

const drawingParts = {
  'xl/drawings/drawing1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="952500" cy="476250"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${OFFICE_REL_NS}" r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`,
  'xl/drawings/_rels/drawing1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/image" Target="../media/image1.png"/></Relationships>`,
  'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${REL_NS}"><Relationship Id="rId9" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
};

const reportWithLogo = () => {
  const original = fixture('exceljs-report.xlsx');
  const image = new Uint8Array(4096).map((_, index) => (index * 7919) % 256);
  return withEntries(original, {
    ...drawingParts,
    'xl/media/image1.png': image,
    [SHEET1]: text(original, SHEET1).replace('</worksheet>', '<drawing r:id="rId9"/></worksheet>'),
  });
};

describe('fillTemplate', () => {
  it('fills shared-string placeholders and leaves sharedStrings.xml untouched', () => {
    const template = placeholderReport();
    const filled = fillTemplate(template, { amount: 42, region: 'South', author: 'Ana' });

    expect(changedEntries(template, filled)).toEqual(['xl/workbook.xml', SHEET1]);
    const xml = text(filled, SHEET1);
    expect(xml).toContain('<c r="B1" s="1"><v>42</v></c>');
    expect(xml).toContain('<c r="A3" t="inlineStr"><is><t>South</t></is></c>');
    expect(xml).toContain(
      '<c r="A7" t="inlineStr"><is><t>Prepared by Ana &amp; {{unknown}}</t></is></c>'
    );

    const sheet = parseExcel(filled).sheets[0];
    expect(cellAt(sheet, 'B1')?.value).toBe(42);
    expect(cellAt(sheet, 'A3')?.value).toBe('South');
    expect(cellAt(sheet, 'A7')?.value).toBe('Prepared by Ana & {{unknown}}');
    expectWellFormed(filled);
  });

  it('fills inline-string and t="str" placeholders', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve">Hello {{name}}!</t></is></c><c r="B1" t="str"><v>{{count}}</v></c><c r="C1" t="inlineStr"><is><r><t>{{flag}}</t></r></is></c></row></sheetData>'
    );
    const filled = fillTemplate(template, { name: 'Lee', count: 3, flag: false });
    expect(sheetData(filled)).toBe(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Hello Lee!</t></is></c><c r="B1"><v>3</v></c><c r="C1" t="b"><v>0</v></c></row></sheetData>'
    );
  });

  it('keeps the style of a whole-cell placeholder for typed values', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1" s="1" t="inlineStr"><is><t>{{day}}</t></is></c><c r="B1" s="1" t="inlineStr"><is><t>{{total}}</t></is></c><c r="C1" s="1" t="inlineStr"><is><t>{{gone}}</t></is></c></row></sheetData>',
      {},
      { styles: DATE_STYLES }
    );
    const filled = fillTemplate(template, {
      day: new Date(2024, 1, 29),
      total: { formula: '=SUM(1,2)' },
      gone: null,
    });
    expect(sheetData(filled)).toBe(
      '<sheetData><row r="1"><c r="A1" s="1"><v>45351</v></c><c r="B1" s="1"><f>SUM(1,2)</f></c><c r="C1" s="1"/></row></sheetData>'
    );
    const sheet = parseExcel(filled).sheets[0];
    expect(calendarDay(dateOf(cellAt(sheet, 'A1')))).toEqual([2024, 2, 29]);
    expect(cellAt(sheet, 'B1')?.formula).toBe('SUM(1,2)');
  });

  it('refuses a Date in a cell without a date number format', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{{day}}</t></is></c></row></sheetData>',
      {},
      { styles: DATE_STYLES }
    );
    expect(() => fillTemplate(template, { day: new Date(2024, 0, 1) })).toThrow(
      /S!A1 needs a date number format/
    );
  });

  it('fills a block downward and rightward with the styles of the placeholder row', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c></row><row r="2"><c r="A2" s="3" t="inlineStr"><is><t>{{rows}}</t></is></c><c r="C2" s="1"/></row><row r="3" ht="20" customHeight="1"><c r="B3"><v>99</v></c></row><row r="6"><c r="A6" t="inlineStr"><is><t>End</t></is></c></row></sheetData>',
      {},
      { styles: DATE_STYLES }
    );
    const filled = fillTemplate(template, {
      rows: [
        ['Ann', 10, new Date(2024, 0, 2)],
        ['Bob', 20, new Date(2024, 0, 3)],
        ['Cy', 30, null],
      ],
    });
    expect(sheetData(filled)).toBe(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c></row>' +
        '<row r="2"><c r="A2" s="3" t="inlineStr"><is><t>Ann</t></is></c><c r="B2" s="3"><v>10</v></c><c r="C2" s="1"><v>45293</v></c></row>' +
        '<row r="3" ht="20" customHeight="1"><c r="A3" s="3" t="inlineStr"><is><t>Bob</t></is></c><c r="B3" s="3"><v>20</v></c><c r="C3" s="1"><v>45294</v></c></row>' +
        '<row r="4"><c r="A4" s="3" t="inlineStr"><is><t>Cy</t></is></c><c r="B4" s="3"><v>30</v></c><c r="C4" s="1"/></row>' +
        '<row r="6"><c r="A6" t="inlineStr"><is><t>End</t></is></c></row></sheetData>'
    );
    const sheet = parseExcel(filled).sheets[0];
    expect(cellAt(sheet, 'B4')?.value).toBe(30);
    expect(calendarDay(dateOf(cellAt(sheet, 'C3')))).toEqual([2024, 1, 3]);
    expectWellFormed(filled);
  });

  it('clears the placeholder of an empty block', () => {
    const template = buildXlsx(
      '<sheetData><row r="2"><c r="A2" s="1" t="inlineStr"><is><t>{{rows}}</t></is></c></row></sheetData>'
    );
    expect(sheetData(fillTemplate(template, { rows: [] }))).toBe(
      '<sheetData><row r="2"><c r="A2" s="1"/></row></sheetData>'
    );
  });

  it('refuses two placeholders that fill the same cell', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{{rows}}</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>{{other}}</t></is></c></row></sheetData>'
    );
    expect(() => fillTemplate(template, { rows: [['a'], ['b']], other: 'x' })).toThrow(
      /Two placeholders fill S!A2/
    );
  });

  it('refuses a value that cannot go inside longer text', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Due {{day}}</t></is></c></row></sheetData>'
    );
    expect(() => fillTemplate(template, { day: new Date() })).toThrow(ExcelBridgeError);
  });

  it('returns every entry unchanged when no placeholder matches', () => {
    const template = placeholderReport();
    const filled = fillTemplate(template, { nothing: 1 });
    expect(changedEntries(template, filled)).toEqual([]);
  });

  it('fills a SheetJS file that stores text as t="str"', () => {
    const original = fixture('sheetjs-report.xlsx');
    const template = withEntries(original, {
      [SHEET1]: text(original, SHEET1).replace('<v>North</v>', '<v>{{region}}</v>'),
    });
    const filled = fillTemplate(template, { region: 'West' });
    expect(cellAt(parseExcel(filled).sheets[0], 'A3')?.value).toBe('West');
    expect(text(filled, 'xl/workbook.xml')).toContain('<calcPr fullCalcOnLoad="1"/></workbook>');
  });
});

describe('patchWorkbook', () => {
  it('rewrites only the edited sheet and workbook.xml', () => {
    const original = fixture('exceljs-report.xlsx');
    const patched = patchWorkbook(original, [
      { sheet: 'Report', cell: 'B3', value: 99 },
      { sheet: 'Report', cell: 'C3', value: new Date(2025, 0, 2) },
    ]);
    expect(changedEntries(original, patched)).toEqual(['xl/workbook.xml', SHEET1]);
    const before = text(original, SHEET1);
    const after = text(patched, SHEET1);
    expect(after).toBe(
      before
        .replace('<c r="B3" s="2"><v>1200.5</v></c>', '<c r="B3" s="2"><v>99</v></c>')
        .replace('<c r="C3" s="3"><v>45351</v></c>', '<c r="C3" s="3"><v>45659</v></c>')
    );
    expect(text(patched, 'xl/workbook.xml')).toContain(
      '<calcPr fullCalcOnLoad="1" calcId="171027"/>'
    );
    const sheet = parseExcel(patched).sheets[0];
    expect(cellAt(sheet, 'B3')?.value).toBe(99);
    expect(calendarDay(dateOf(cellAt(sheet, 'C3')))).toEqual([2025, 1, 2]);
    expectWellFormed(patched);
  });

  it('inserts new cells in column order and new rows in row order', () => {
    const template = buildXlsx(
      '<dimension ref="B2:D5"/><sheetData><row r="2" spans="2:4"><c r="B2"><v>1</v></c><c r="D2"><v>2</v></c></row><row r="5"/></sheetData><extLst><ext uri="{X}"><keep/></ext></extLst>'
    );
    const patched = patchWorkbook(template, [
      { sheet: 'S', cell: 'E2', value: 'e' },
      { sheet: 'S', cell: 'A2', value: 'a' },
      { sheet: 'S', cell: 'C2', value: 'c' },
      { sheet: 'S', cell: 'A9', value: 9 },
      { sheet: 'S', cell: 'B1', value: 1 },
      { sheet: 'S', cell: 'A3', value: 3 },
      { sheet: 'S', cell: 'B5', value: 5 },
    ]);
    const xml = text(patched, SHEET1);
    expect(xml).toContain('<dimension ref="A1:E9"/>');
    expect(xml).toContain('<extLst><ext uri="{X}"><keep/></ext></extLst>');
    const order = [...xml.matchAll(/<(row|c) r="([A-Z]*\d+)"/g)].map(match => match[2]);
    expect(order).toEqual([
      '1',
      'B1',
      '2',
      'A2',
      'B2',
      'C2',
      'D2',
      'E2',
      '3',
      'A3',
      '5',
      'B5',
      '9',
      'A9',
    ]);
    expect(xml).not.toContain('spans');
    expectWellFormed(patched);
    const sheet = parseExcel(patched).sheets[0];
    expect(
      ['B1', 'A2', 'B2', 'C2', 'D2', 'E2', 'A3', 'B5', 'A9'].map(ref => cellAt(sheet, ref)?.value)
    ).toEqual([1, 'a', 1, 'c', 2, 'e', 3, 5, 9]);
  });

  it('writes explicit references when it inserts next to implicit ones', () => {
    const template = buildXlsx(
      '<sheetData><row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row></sheetData>'
    );
    const patched = patchWorkbook(template, [
      { sheet: 'S', cell: 'D1', value: 4 },
      { sheet: 'S', cell: 'A4', value: 5 },
    ]);
    expect(sheetData(patched)).toBe(
      '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="D1"><v>4</v></c></row><row r="2"><c><v>3</v></c></row><row r="4"><c r="A4"><v>5</v></c></row></sheetData>'
    );
    expect(cellAt(parseExcel(patched).sheets[0], 'A2')?.value).toBe(3);
  });

  it('fills an empty sheetData', () => {
    const patched = patchWorkbook(buildXlsx('<sheetData/>'), [
      { sheet: 'S', cell: 'B2', value: 'x' },
    ]);
    expect(sheetData(patched)).toBe(
      '<sheetData><row r="2"><c r="B2" t="inlineStr"><is><t>x</t></is></c></row></sheetData>'
    );
  });

  it('escapes text the way the writer does', () => {
    const patched = patchWorkbook(buildXlsx('<sheetData/>'), [
      { sheet: 'S', cell: 'A1', value: ' <a & b>\r_x0041_ ' },
    ]);
    expect(sheetData(patched)).toContain(
      '<t xml:space="preserve"> &lt;a &amp; b&gt;_x000D__x005F_x0041_ </t>'
    );
    expect(cellAt(parseExcel(patched).sheets[0], 'A1')?.value).toBe(' <a & b>\r_x0041_ ');
  });

  it('drops the cached value of an edited formula', () => {
    const original = fixture('hucre-report.xlsx');
    const patched = patchWorkbook(original, [
      { sheet: 'Report', cell: 'B5', value: { formula: 'SUM(B3:B3)*2' } },
      { sheet: 'Report', cell: 'B3', value: 7 },
    ]);
    expect(text(patched, SHEET1)).toContain('<c r="B5"><f>SUM(B3:B3)*2</f></c>');
    expect(cellAt(parseExcel(patched).sheets[0], 'B5')?.formula).toBe('SUM(B3:B3)*2');
  });

  it('removes calcChain.xml with its override and relationship', () => {
    const calcChainType = `${OFFICE_REL_NS}/calcChain`;
    const template = zipSync({
      '[Content_Types].xml': strToU8(
        '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="main"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>'
      ),
      '_rels/.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="${REL_NS}"/>`),
      'xl/workbook.xml': strToU8(
        `<?xml version="1.0"?><workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="x">S!$A$1</definedName></definedNames><extLst><ext uri="{Y}"/></extLst></workbook>`
      ),
      'xl/_rels/workbook.xml.rels': strToU8(
        `<?xml version="1.0"?><Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${calcChainType}" Target="calcChain.xml"/></Relationships>`
      ),
      [SHEET1]: strToU8(
        `<?xml version="1.0"?><worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row></sheetData></worksheet>`
      ),
      'xl/calcChain.xml': strToU8(
        `<?xml version="1.0"?><calcChain xmlns="${SPREADSHEET_NS}"><c r="A1" i="1"/></calcChain>`
      ),
    });
    const patched = patchWorkbook(template, [{ sheet: 'S', cell: 'B1', value: 1 }]);
    const entries = unzipSync(patched);
    expect(entries['xl/calcChain.xml']).toBeUndefined();
    expect(text(patched, '[Content_Types].xml')).not.toContain('calcChain');
    expect(text(patched, 'xl/_rels/workbook.xml.rels')).not.toContain('calcChain');
    expect(text(patched, 'xl/_rels/workbook.xml.rels')).toContain('Id="rId1"');
    expect(text(patched, 'xl/workbook.xml')).toContain(
      '</definedNames><calcPr fullCalcOnLoad="1"/><extLst>'
    );
    expectWellFormed(patched);
  });

  it('keeps drawings, images and the sheet drawing reference untouched', () => {
    const template = reportWithLogo();
    const patched = patchWorkbook(template, [{ sheet: 'Report', cell: 'A3', value: 'South' }]);
    const before = unzipSync(template);
    const after = unzipSync(patched);
    for (const path of [...Object.keys(drawingParts), 'xl/media/image1.png']) {
      expect(after[path], path).toEqual(before[path]);
    }
    expect(changedEntries(template, patched)).toEqual(['xl/workbook.xml', SHEET1]);
    expect(text(patched, SHEET1)).toContain('<drawing r:id="rId9"/></worksheet>');
    expect(cellAt(parseExcel(patched).sheets[0], 'A3')?.value).toBe('South');
  });

  it('works on worksheets that use a namespace prefix', () => {
    const template = withEntries(buildXlsx('<sheetData/>'), {
      [SHEET1]: `<?xml version="1.0"?><x:worksheet xmlns:x="${SPREADSHEET_NS}"><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>{{v}}</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>`,
    });
    const filled = fillTemplate(template, { v: 'ok' });
    expect(text(filled, SHEET1)).toContain(
      '<x:c r="A1" t="inlineStr"><x:is><x:t>ok</x:t></x:is></x:c>'
    );
    const patched = patchWorkbook(template, [{ sheet: 'S', cell: 'B2', value: 2 }]);
    expect(text(patched, SHEET1)).toContain('<x:row r="2"><x:c r="B2"><x:v>2</x:v></x:c></x:row>');
    expect(cellAt(parseExcel(patched).sheets[0], 'B2')?.value).toBe(2);
  });

  describe('shared and array formulas', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">B1*2</f><v>0</v></c><c r="C1"><f t="array" ref="C1:D2">E1:F2</f><v>0</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>0</v></c></row></sheetData>'
    );

    it('refuses to edit the master of a shared formula', () => {
      expect(() => patchWorkbook(template, [{ sheet: 'S', cell: 'A1', value: 1 }])).toThrow(
        expect.objectContaining({ code: 'UNSUPPORTED' })
      );
    });

    it('refuses to edit a cell inside an array formula', () => {
      expect(() => patchWorkbook(template, [{ sheet: 'S', cell: 'D2', value: 1 }])).toThrow(
        /inside an array formula/
      );
    });

    it('turns a shared-formula follower into a plain value', () => {
      const patched = patchWorkbook(template, [{ sheet: 'S', cell: 'A2', value: 5 }]);
      expect(sheetData(patched)).toContain('<row r="2"><c r="A2"><v>5</v></c></row>');
    });
  });

  it('rejects unknown sheets, bad references and bad options', () => {
    const original = fixture('exceljs-report.xlsx');
    expect(() => patchWorkbook(original, [{ sheet: 'Nope', cell: 'A1', value: 1 }])).toThrow(
      /No sheet named "Nope"/
    );
    expect(() => patchWorkbook(original, [{ sheet: 'Report', cell: 'A0', value: 1 }])).toThrow(
      /Invalid cell reference/
    );
    expect(() => patchWorkbook(original, [], { maxPartBytes: 0 })).toThrow(/maxPartBytes/);
    expect(() => patchWorkbook(new Uint8Array([1, 2, 3]), [])).toThrow(
      expect.objectContaining({ code: 'INVALID_FILE' })
    );
  });

  it('respects the reader limits', () => {
    const original = fixture('exceljs-report.xlsx');
    expect(() => patchWorkbook(original, [], { maxPartBytes: 1000 })).toThrow(
      expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxPartBytes' })
    );
    expect(() => fillTemplate(original, {}, { maxTotalBytes: 5000 })).toThrow(
      expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxTotalBytes' })
    );
  });

  it('accepts an ArrayBuffer', () => {
    const original = fixture('exceljs-report.xlsx');
    const buffer = original.buffer.slice(
      original.byteOffset,
      original.byteOffset + original.byteLength
    );
    const patched = patchWorkbook(buffer as ArrayBuffer, [
      { sheet: 'Hidden', cell: 'A1', value: 'shown' },
    ]);
    expect(parseExcel(patched).sheets[1].data[0][0].value).toBe('shown');
  });
});
