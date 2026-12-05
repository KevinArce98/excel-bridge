import { describe, it, expect } from 'vitest';
import { unzipSync, strFromU8 } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  createExcelWorkbookStream,
  definedNames as nameList,
  pageSetup,
  parseExcel,
  sheetView,
  streamToBuffer,
} from '../src';
import type { DefinedNameInput, ExcelData, PageSetup, SheetView } from '../src';
import { part } from './helpers/read';

const write = (
  sheet: Partial<ExcelData>,
  { definedNames }: { definedNames?: DefinedNameInput[] } = {}
) =>
  new ExcelWriter(
    definedNames ? { definedNames: nameList(definedNames) } : {}
  ).createWorkbookBuffer([
    {
      data: [
        ['a', 'b'],
        [1, 2],
      ],
      ...sheet,
    },
  ]);

const sheetXml = (bytes: Uint8Array) => part(bytes, 'xl/worksheets/sheet1.xml');

const expectWellFormed = (bytes: Uint8Array) => {
  const files = unzipSync(bytes);
  for (const [path, content] of Object.entries(files)) {
    if (path.endsWith('.xml') || path.endsWith('.rels')) {
      expect(XMLValidator.validate(strFromU8(content)), path).toBe(true);
    }
  }
};

const fullSetup = {
  view: { tabColor: '#FF0000', rightToLeft: true, showGridLines: false, zoom: 85 },
  pageSetup: {
    orientation: 'landscape' as const,
    paperSize: 'a4' as const,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { left: 0.5, right: 0.5 },
    horizontalCentered: true,
    printGridLines: true,
    header: '&C&"Arial,Bold"Report & <Q1>',
    footer: 'Page &P of &N',
    printArea: 'A1:B2',
    printTitleRows: '1:1',
    printTitleColumns: 'A:A',
  },
  rowOutlineLevels: { 1: 1 },
  columnOutlineLevels: { 1: 2 },
};

const wrap = <T extends { view?: SheetView; pageSetup?: PageSetup }>({
  view,
  pageSetup: setup,
  ...rest
}: T) => ({
  ...rest,
  ...(view ? { view: sheetView(view) } : {}),
  ...(setup ? { pageSetup: pageSetup(setup) } : {}),
});

describe('sheet view and page setup', () => {
  it('writes the parts in schema order and keeps the file well formed', () => {
    const bytes = write({ options: wrap(fullSetup) });
    const xml = sheetXml(bytes);

    const order = [
      '<sheetPr>',
      '<sheetViews>',
      '<sheetFormatPr',
      '<cols>',
      '<sheetData>',
      '<printOptions',
      '<pageMargins',
      '<pageSetup',
      '<headerFooter>',
    ].map(tag => xml.indexOf(tag));
    expect(order.every(index => index >= 0)).toBe(true);
    expect([...order].sort((a, b) => a - b)).toEqual(order);
    expect(xml).toContain('<tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/>');
    expect(xml).toContain(
      '<sheetView workbookViewId="0" rightToLeft="1" showGridLines="0" zoomScale="85" zoomScaleNormal="85">'
    );
    expect(xml).toContain('<row r="2" outlineLevel="1">');
    expect(xml).toContain('outlineLevel="2"/>');
    expect(xml).toContain(
      '<pageSetup paperSize="9" fitToWidth="1" fitToHeight="0" orientation="landscape"/>'
    );
    expect(xml).toContain('&amp;C&amp;"Arial,Bold"Report &amp; &lt;Q1&gt;');
    expect(part(bytes, 'xl/workbook.xml')).toContain(
      `<definedName name="_xlnm.Print_Area" localSheetId="0">'Sheet1'!$A$1:$B$2</definedName>`
    );
    expect(part(bytes, 'xl/workbook.xml')).toContain(
      `<definedName name="_xlnm.Print_Titles" localSheetId="0">'Sheet1'!$A:$A,'Sheet1'!$1:$1</definedName>`
    );
    expectWellFormed(bytes);
  });

  it('reads everything back and keeps it through a Workbook round trip', () => {
    const bytes = write({ options: wrap(fullSetup) });
    const expected = {
      view: fullSetup.view,
      rowOutlineLevels: { 1: 1 },
      columnOutlineLevels: { 1: 2 },
      pageSetup: {
        ...fullSetup.pageSetup,
        margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
      },
    };

    expect(parseExcel(bytes).sheets[0]).toMatchObject(expected);
    const saved = Workbook.fromBuffer(bytes).toBuffer();
    expect(parseExcel(saved).sheets[0]).toMatchObject(expected);
  });

  it('writes nothing new when no option is set', () => {
    const xml = sheetXml(write({}));

    for (const tag of [
      '<sheetPr',
      '<sheetViews',
      '<sheetFormatPr',
      '<pageSetup',
      '<headerFooter',
    ]) {
      expect(xml).not.toContain(tag);
    }
  });

  it.each([
    ['a zoom below 10', { view: { zoom: 5 } }],
    ['a fractional zoom', { view: { zoom: 50.5 } }],
    ['a bad tab colour', { view: { tabColor: 'red' } }],
    ['an unknown paper size', { pageSetup: { paperSize: 'b9' } }],
    ['a scale over 400', { pageSetup: { scale: 500 } }],
    ['a negative margin', { pageSetup: { margins: { top: -1 } } }],
    ['an unknown orientation', { pageSetup: { orientation: 'sideways' } }],
    ['a header over 255 characters', { pageSetup: { header: 'x'.repeat(256) } }],
    ['a bad print area', { pageSetup: { printArea: 'nope' } }],
    ['bad print title rows', { pageSetup: { printTitleRows: 'A:B' } }],
    ['bad print title columns', { pageSetup: { printTitleColumns: '1:2' } }],
    ['an outline level over 7', { rowOutlineLevels: { 0: 8 } }],
    ['a fractional outline level', { columnOutlineLevels: { 0: 1.5 } }],
  ])('rejects %s', (_, options) => {
    expect(() => write({ options: wrap(options as never) })).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
  });

  it('writes the same parts from the streaming writer', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([
        {
          rows: [
            ['a', 'b'],
            [1, 2],
          ],
          ...wrap(fullSetup),
        },
      ])
    );

    expect(parseExcel(bytes).sheets[0]).toMatchObject({
      view: fullSetup.view,
      rowOutlineLevels: { 1: 1 },
      pageSetup: { printArea: 'A1:B2', orientation: 'landscape' },
    });
    expectWellFormed(bytes);
  });
});

describe('defined names', () => {
  const names = [
    { name: 'Rates', refersTo: "='Sheet1'!$B$2:$B$2" },
    { name: 'Local_total', refersTo: 'SUM(Sheet1!$A$2:$B$2)', sheet: 'Sheet1', hidden: true },
  ];

  it('writes workbook and sheet scoped names and reads them back', () => {
    const bytes = write({}, { definedNames: names });

    expect(part(bytes, 'xl/workbook.xml')).toContain(
      `<definedName name="Rates">'Sheet1'!$B$2:$B$2</definedName>`
    );
    expect(parseExcel(bytes).definedNames).toEqual([
      { name: 'Rates', refersTo: "'Sheet1'!$B$2:$B$2" },
      { name: 'Local_total', refersTo: 'SUM(Sheet1!$A$2:$B$2)', sheet: 'Sheet1', hidden: true },
    ]);
  });

  it('keeps names through a Workbook round trip and follows renames', () => {
    const workbook = Workbook.fromBuffer(write({}, { definedNames: names }));
    workbook.renameSheet('Sheet1', 'Data');
    workbook.setDefinedName({ name: 'rates', refersTo: 'Data!$C$1' });

    expect(parseExcel(workbook.toBuffer()).definedNames).toEqual([
      { name: 'Local_total', refersTo: 'SUM(Sheet1!$A$2:$B$2)', sheet: 'Data', hidden: true },
      { name: 'rates', refersTo: 'Data!$C$1' },
    ]);
  });

  it.each([
    ['a name that looks like a cell', [{ name: 'A1', refersTo: '1' }]],
    ['a name that looks like R1C1', [{ name: 'R2C3', refersTo: '1' }]],
    ['a name with a space', [{ name: 'my name', refersTo: '1' }]],
    ['a reserved name', [{ name: '_xlnm.Print_Area', refersTo: '1' }]],
    ['an unknown sheet', [{ name: 'Scoped', refersTo: '1', sheet: 'Missing' }]],
    ['an empty formula', [{ name: 'Empty', refersTo: '' }]],
    [
      'a duplicate in one scope',
      [
        { name: 'Twice', refersTo: '1' },
        { name: 'twice', refersTo: '2' },
      ],
    ],
  ])('rejects %s', (_, definedNames) => {
    expect(() => write({}, { definedNames })).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
  });

  it('asks for the helpers when given plain objects', () => {
    expect(() => write({ options: { view: { zoom: 90 } } as never })).toThrow(
      'Create sheetView with sheetView() from excel-bridge'
    );
    expect(() => write({ options: { pageSetup: { scale: 90 } } as never })).toThrow(
      'Create pageSetup with pageSetup() from excel-bridge'
    );
    expect(() =>
      new ExcelWriter({
        definedNames: [{ name: 'A', refersTo: '1' }] as never,
      }).createWorkbookBuffer([{ data: [] }])
    ).toThrow('Create definedNames with definedNames() from excel-bridge');
  });

  it('validates when the helper is called', () => {
    expect(() => sheetView({ zoom: 5 })).toThrow(/Zoom/);
    expect(() => pageSetup({ printTitleRows: 'A:B' })).toThrow(/row span/);
    expect(() => nameList([{ name: 'A1', refersTo: '1' }])).toThrow(/Invalid defined name/);
  });

  it('allows one name in two scopes', () => {
    expect(() =>
      write(
        {},
        {
          definedNames: [
            { name: 'Same', refersTo: '1' },
            { name: 'Same', refersTo: '2', sheet: 'Sheet1' },
          ],
        }
      )
    ).not.toThrow();
  });
});

describe('Workbook setters', () => {
  it('sets view, page setup and outline levels', () => {
    const workbook = Workbook.create();
    workbook.addSheet('S', [['x'], ['y']]);
    workbook.setSheetView('S', { zoom: 120 });
    workbook.setPageSetup('S', { orientation: 'landscape', printArea: 'A1:A2' });
    workbook.setRowOutlineLevel('S', 1, 1);
    workbook.setColumnOutlineLevel('S', 0, 1);

    const sheet = parseExcel(workbook.toBuffer()).sheets[0];
    expect(sheet).toMatchObject({
      view: { zoom: 120 },
      pageSetup: { orientation: 'landscape', printArea: 'A1:A2' },
      rowOutlineLevels: { 1: 1 },
      columnOutlineLevels: { 0: 1 },
    });
    expect(() => workbook.setSheetView('S', { zoom: 1000 })).toThrow();
    expect(workbook.getSheetView('S')).toEqual({ zoom: 120 });
    workbook.setRowOutlineLevel('S', 1, 0);
    expect(workbook.getRowOutlineLevel('S', 1)).toBe(0);
  });
});

describe('layout edge cases', () => {
  it('rejects a NaN row outline level', () => {
    expect(() => write({ options: { rowOutlineLevels: { 0: Number.NaN } } })).toThrow(
      /outline level/
    );
  });
});
