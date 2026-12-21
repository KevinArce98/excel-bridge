import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  image,
  note,
  parseExcel as parseExcelWithOptions,
  readNotes,
  readProtection,
  readTables,
  sheetProtection,
  table,
  workbookProtection,
} from '../src';
import type { ExcelData, SheetNote } from '../src';
import { buildXlsx, REL_NS, SPREADSHEET_NS } from './helpers/xlsx';
import { part } from './helpers/read';

const parseExcel = (input: Parameters<typeof parseExcelWithOptions>[0]) =>
  parseExcelWithOptions(input, {
    notes: readNotes(),
    tables: readTables(),
    protection: readProtection(),
  });

const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1,
  0, 0, 0, 1, 8, 2, 0, 0, 0,
]);

const write = (sheets: ExcelData[]) => new ExcelWriter().createWorkbookBuffer(sheets);

const files = (bytes: Uint8Array) =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([path, content]) => [path, strFromU8(content)])
  );

describe('note()', () => {
  it('normalises the cell and keeps only the options given', () => {
    expect(note('$b$2', 'Hi').note).toEqual({ cell: 'B2', text: 'Hi' });
    expect(
      note('C3', 'Hi', { author: 'Ann', width: 200, height: 100, visible: true }).note
    ).toEqual({ cell: 'C3', text: 'Hi', author: 'Ann', width: 200, height: 100, visible: true });
    expect(note('A1', '', { author: '', visible: false }).note).toEqual({ cell: 'A1', text: '' });
  });

  it.each([
    [() => note('A1:B2', 'x'), 'A note goes on one cell, not the range A1:B2'],
    [() => note('nope', 'x'), 'Invalid range format'],
    [() => note('A1', 5 as unknown as string), 'The note on A1 needs text'],
    [() => note('A1', 'x'.repeat(32768)), "over Excel's limit of 32767"],
    [() => note('A1', 'x', { author: 1 as unknown as string }), 'must be a string'],
    [() => note('A1', 'x', { visible: 'yes' as unknown as boolean }), 'must be true or false'],
    [() => note('A1', 'x', { width: 0 }), 'Note width 0 must be a whole number from 1 to 4000'],
    [() => note('A1', 'x', { height: 4001 }), 'Note height 4001'],
  ])('rejects bad input %#', (create, message) => {
    expect(create).toThrow(message);
  });
});

describe('writing notes', () => {
  const bytes = write([
    {
      data: [['a', 'b']],
      notes: [
        note('B1', 'Second <&>', { author: 'Ann' }),
        note('A1', 'First\nline', { author: 'Bob', visible: true, width: 200, height: 100 }),
        note('A3', 'No author'),
      ],
    },
  ]);
  const parts = files(bytes);

  it('writes the comments part with authors and sorted comments', () => {
    const comments = parts['xl/comments1.xml'];

    expect(comments).toContain(
      '<authors><author>Bob</author><author>Ann</author><author></author></authors>'
    );
    expect(comments.indexOf('ref="A1"')).toBeLessThan(comments.indexOf('ref="B1"'));
    expect(comments).toContain(
      '<comment ref="B1" authorId="1"><text><r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">Second &lt;&amp;&gt;</t></r></text></comment>'
    );
  });

  it('writes one VML shape per note with its anchor, row and column', () => {
    const vml = parts['xl/drawings/vmlDrawing1.vml'];

    expect(vml).toContain('<o:idmap v:ext="edit" data="1"/>');
    expect(vml).toContain('id="_x0000_s1025"');
    expect(vml).toContain('id="_x0000_s1027"');
    expect(vml.match(/ObjectType="Note"/g)).toHaveLength(3);
    expect(vml).toContain('width:150pt;height:75pt;z-index:1" fillcolor="#ffffe1"');
    expect(vml).toContain('<x:Anchor>1, 15, 0, 2, 4, 23, 5, 2</x:Anchor>');
    expect(vml).toContain('<x:Row>0</x:Row><x:Column>0</x:Column><x:Visible/>');
    expect(vml).toContain('height:59.25pt;z-index:2;visibility:hidden');
    expect(vml).toContain('<x:Row>2</x:Row><x:Column>0</x:Column></x:ClientData>');
  });

  it('writes well-formed parts', () => {
    for (const path of ['xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml']) {
      expect(XMLValidator.validate(parts[path]), path).toBe(true);
    }
  });

  it('wires the relationships, content types and legacyDrawing', () => {
    expect(parts['[Content_Types].xml']).toContain(
      '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
    );
    expect(parts['[Content_Types].xml']).toContain(
      '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>'
    );
    expect(parts['xl/worksheets/_rels/sheet1.xml.rels']).toContain(
      'Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"'
    );
    expect(parts['xl/worksheets/_rels/sheet1.xml.rels']).toContain(
      'Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"'
    );
    expect(parts['xl/worksheets/sheet1.xml']).toContain(
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    );
    expect(parts['xl/worksheets/sheet1.xml']).toMatch(
      /<legacyDrawing r:id="rId1"\/>\n<\/worksheet>$/
    );
  });

  it('places legacyDrawing after drawing and numbers after hyperlinks', () => {
    const sheet = files(
      write([
        {
          data: [['a']],
          hyperlinks: [{ range: 'A1', url: 'https://example.com' }],
          images: [image(PNG, 'C3')],
          notes: [note('A1', 'x')],
        },
      ])
    )['xl/worksheets/sheet1.xml'];

    expect(sheet).toMatch(/<drawing r:id="rId2"\/>\n {2}<legacyDrawing r:id="rId3"\/>/);
  });

  it('numbers the parts of each sheet and their shape blocks', () => {
    const many = Array.from({ length: 1100 }, (_, index) => note(`A${index + 1}`, `n${index}`));
    const parts = files(
      write([
        { data: [], notes: [note('A1', 'x')] },
        { data: [] },
        { data: [], notes: many },
        { data: [], notes: [note('B2', 'y')] },
      ])
    );

    expect(
      Object.keys(parts)
        .filter(path => /comments|vml/.test(path))
        .sort()
    ).toEqual([
      'xl/comments1.xml',
      'xl/comments2.xml',
      'xl/comments3.xml',
      'xl/drawings/vmlDrawing1.vml',
      'xl/drawings/vmlDrawing2.vml',
      'xl/drawings/vmlDrawing3.vml',
    ]);
    expect(parts['xl/drawings/vmlDrawing2.vml']).toContain('data="2,3"');
    expect(parts['xl/drawings/vmlDrawing2.vml']).toContain('id="_x0000_s3148"');
    expect(parts['xl/drawings/vmlDrawing3.vml']).toContain('data="4"');
    expect(parts['xl/drawings/vmlDrawing3.vml']).toContain('id="_x0000_s4097"');
    expect(parts['xl/worksheets/_rels/sheet4.xml.rels']).toContain('../comments3.xml');
  });

  it('rejects two notes on one cell and entries not made by note()', () => {
    expect(() => write([{ data: [], notes: [note('A1', 'x'), note('$A$1', 'y')] }])).toThrow(
      'Two notes on cell A1'
    );
    expect(() =>
      write([{ data: [], notes: [{ note: { cell: 'A1', text: 'x' } } as unknown as SheetNote] }])
    ).toThrow('Create each entry of notes with note()');
  });
});

describe('reading notes', () => {
  it('reads text, author, size and visibility back', () => {
    const sheet = parseExcel(
      write([
        {
          data: [['a']],
          notes: [
            note('A1', 'Hello\nthere', { author: 'Ann', visible: true, width: 300 }),
            note('B2', 'Plain'),
          ],
        },
      ])
    ).sheets[0];

    expect(sheet.notes).toEqual([
      { cell: 'A1', text: 'Hello\nthere', author: 'Ann', width: 300, visible: true },
      { cell: 'B2', text: 'Plain' },
    ]);
  });

  const excelNotes = (vml?: string, legacy = '<legacyDrawing r:id="rId2"/>') =>
    buildXlsx(`<sheetData/>${legacy}`, {
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="/xl/comments/comment1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/commentsDrawing1.vml"/></Relationships>`
      ),
      'xl/comments/comment1.xml': strToU8(
        `<comments xmlns="${SPREADSHEET_NS}"><authors><author>Kevin</author></authors><commentList><comment ref="c3" authorId="0"><text><r><rPr><b/></rPr><t>Kevin:</t></r><r><t xml:space="preserve">\nnote</t></r></text></comment><comment authorId="0"><text><t>no ref</t></text></comment><comment ref="D4" authorId="7"><text><t>unknown author</t></text></comment></commentList></comments>`
      ),
      ...(vml === undefined ? {} : { 'xl/drawings/commentsDrawing1.vml': strToU8(vml) }),
    });

  it('reads notes from Excel-style parts with any part names', () => {
    const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shapetype id="t"/><v:shape id="a" style='position:absolute;
 margin-left:59.25pt;width:150pt;height:59.25pt;z-index:1'><x:ClientData ObjectType="Note"><x:Anchor>1</x:Anchor><x:Row>2</x:Row><x:Column>2</x:Column><x:Visible/></x:ClientData></v:shape><v:shape id="b"><x:ClientData ObjectType="Button"><x:Row>3</x:Row><x:Column>3</x:Column><x:Visible/></x:ClientData></v:shape><br></xml>`;

    expect(parseExcel(excelNotes(vml)).sheets[0].notes).toEqual([
      { cell: 'C3', text: 'Kevin:\nnote', author: 'Kevin', width: 200, visible: true },
      { cell: 'D4', text: 'unknown author' },
    ]);
  });

  it('reads notes without their drawing', () => {
    expect(parseExcel(excelNotes(undefined)).sheets[0].notes).toEqual([
      { cell: 'C3', text: 'Kevin:\nnote', author: 'Kevin' },
      { cell: 'D4', text: 'unknown author' },
    ]);
    expect(parseExcel(excelNotes('<x:Row>2</x:Row>', '')).sheets[0].notes?.[0]).not.toHaveProperty(
      'visible'
    );
  });

  it('skips a malformed comments part', () => {
    const bytes = buildXlsx('<sheetData/>', {
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>`
      ),
      'xl/comments1.xml': strToU8('<comments><broken'),
    });

    expect(parseExcel(bytes).sheets[0]).not.toHaveProperty('notes');
  });
});

describe('notes in a Workbook', () => {
  const source = () =>
    write([
      {
        data: [['a']],
        notes: [note('A1', 'Keep me', { author: 'Ann', visible: true, height: 120 })],
        options: { name: 'S' },
      },
    ]);

  it('keeps notes through a round trip', () => {
    const workbook = Workbook.fromBuffer(source());

    expect(workbook.getNotes('S')).toEqual([
      { cell: 'A1', text: 'Keep me', author: 'Ann', height: 120, visible: true },
    ]);
    expect(parseExcel(workbook.toBuffer()).sheets[0].notes).toEqual(workbook.getNotes('S'));
  });

  it('adds, replaces and removes notes', () => {
    const workbook = Workbook.fromBuffer(source());
    workbook.setNote('S', 'b2', 'New');
    workbook.setNote('S', 'A1', 'Replaced', { author: 'Bob' });

    expect(workbook.getNotes('S')).toEqual([
      { cell: 'B2', text: 'New' },
      { cell: 'A1', text: 'Replaced', author: 'Bob' },
    ]);

    workbook.removeNote('S', '$A$1');
    workbook.getNotes('S')[0].text = 'not stored';

    expect(parseExcel(workbook.toBuffer()).sheets[0].notes).toEqual([{ cell: 'B2', text: 'New' }]);
    expect(() => workbook.setNote('S', 'A1:B1', 'x')).toThrow('one cell');
  });

  it('drops a loaded note it could not write', () => {
    const bytes = buildXlsx('<sheetData/>', {
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>`
      ),
      'xl/comments1.xml': strToU8(
        `<comments xmlns="${SPREADSHEET_NS}"><authors/><commentList><comment ref="A1:B2" authorId="0"><text><t>range</t></text></comment><comment ref="A1" authorId="0"><text><t>ok</t></text></comment></commentList></comments>`
      ),
    });

    expect(Workbook.fromBuffer(bytes).getNotes('S')).toEqual([{ cell: 'A1', text: 'ok' }]);
  });

  it('writes no note parts when a sheet has none', () => {
    const bytes = write([{ data: [['a']], notes: [] }]);

    expect(Object.keys(unzipSync(bytes)).some(path => /comments|vml/.test(path))).toBe(false);
    expect(part(bytes, 'xl/worksheets/sheet1.xml')).not.toContain('xmlns:r');
  });
});

describe('reading notes, tables and protection is opt-in', () => {
  const bytes = new ExcelWriter({ protection: workbookProtection() }).createWorkbookBuffer([
    {
      data: [
        ['Item', 'Qty'],
        ['a', 1],
      ],
      notes: [note('A1', 'Header')],
      tables: [table('A1:B2', { name: 'Items' })],
      options: { name: 'S', protection: sheetProtection() },
    },
  ]);

  it('leaves them out by default', () => {
    const parsed = parseExcelWithOptions(bytes);
    expect(parsed).not.toHaveProperty('protection');
    expect(parsed.sheets[0]).not.toHaveProperty('notes');
    expect(parsed.sheets[0]).not.toHaveProperty('tables');
    expect(parsed.sheets[0]).not.toHaveProperty('protection');
  });

  it('reads each one only when its helper is passed', () => {
    expect(parseExcelWithOptions(bytes, { notes: readNotes() }).sheets[0]).toMatchObject({
      notes: [{ cell: 'A1', text: 'Header' }],
    });
    const tablesOnly = parseExcelWithOptions(bytes, { tables: readTables() }).sheets[0];
    expect(tablesOnly.tables).toEqual([{ range: 'A1:B2', name: 'Items' }]);
    expect(tablesOnly).not.toHaveProperty('notes');
    const protectionOnly = parseExcelWithOptions(bytes, { protection: readProtection() });
    expect(protectionOnly.protection).toEqual({});
    expect(protectionOnly.sheets[0].protection).toEqual({});
  });

  it('rejects a value that was not made by the helper', () => {
    for (const [option, helper] of [
      ['notes', 'readNotes'],
      ['tables', 'readTables'],
      ['protection', 'readProtection'],
    ] as const) {
      expect(() => parseExcelWithOptions(bytes, { [option]: { kind: 'other' } } as never)).toThrow(
        expect.objectContaining({
          code: 'INVALID_INPUT',
          message: `Create ${option} with ${helper}() from excel-bridge`,
        })
      );
    }
  });
});
