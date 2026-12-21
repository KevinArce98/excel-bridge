import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  parseExcel as parseWithOptions,
  readTables,
  table,
  tableStyle,
} from '../src';
import type { CellValue, ExcelData, TableStyleElements, TableStylePart } from '../src';
import { qualifyFormula } from '../src/tables';
import { REL_NS, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';

const parseExcel = (bytes: Uint8Array) => parseWithOptions(bytes, { tables: readTables() });

const files = (bytes: Uint8Array) =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([path, content]) => [path, strFromU8(content)])
  );

const data = (): CellValue[][] => [
  ['Item', 'Price', 'Qty', 'Total'],
  ['Pen', 2, 3],
  ['Ink', 4, 5],
  [],
];

const brand: TableStyleElements = {
  wholeTable: {
    border: { top: 'thin', bottom: 'thin', horizontal: { style: 'thin', color: '#D9D9D9' } },
  },
  headerRow: { bold: true, color: '#FFFFFF', background: '#1F4E79' },
  totalRow: { bold: true, italic: true, underline: true, strike: true, border: { top: 'double' } },
  firstRowStripe: { background: '#DDEBF7' },
  lastColumn: { border: true },
  firstColumn: { border: 'medium' },
  secondRowStripe: { border: { style: 'dashed', color: '#00FF00' } },
};

const write = (sheets: ExcelData[], tableStyles?: TableStylePart[]) =>
  new ExcelWriter({ tableStyles }).createWorkbookBuffer(sheets);

describe('qualifyFormula', () => {
  it.each([
    ['SUBTOTAL(109,[Sales])*2', 'SUBTOTAL(109,T[Sales])*2'],
    ['[@Price]*[@Qty]', 'T[[#This Row],[Price]]*T[[#This Row],[Qty]]'],
    ['[@[Unit Price]]', 'T[[#This Row],[Unit Price]]'],
    ['ROWS([@])', 'ROWS(T[#This Row])'],
    ['[[#This Row],[Price]]', 'T[[#This Row],[Price]]'],
    ['Other[Price]+Other[@Qty]', 'Other[Price]+Other[[#This Row],[Qty]]'],
    ['"[x]"&\'[Book.xlsx]S\'!A1', '"[x]"&\'[Book.xlsx]S\'!A1'],
    ['[1]Sheet1!A1+[2]', '[1]Sheet1!A1+T[2]'],
    ["[Col']x]", "T[Col']x]"],
    ['"a""b"&[A]', '"a""b"&T[A]'],
    ['[unclosed', '[unclosed'],
    ["A1&'unclosed", "A1&'unclosed"],
  ])('qualifies %s', (formula, expected) => {
    expect(qualifyFormula(formula, 'T')).toBe(expected);
  });
});

describe('tables with formulas', () => {
  const sheet = (): ExcelData => ({
    data: data(),
    tables: [
      table('A1:D4', {
        name: 'Sales',
        calculatedColumns: { Total: '[@Price]*[@Qty]' },
        totalsRow: {
          Item: { label: 'Total' },
          Qty: 'sum',
          Total: { formula: 'SUBTOTAL(109,[Total])*2' },
        },
      }),
    ],
  });

  it('writes the custom total and the calculated column', () => {
    const output = files(write([sheet()]));
    expect(output['xl/tables/table1.xml']).toContain(
      '<tableColumn id="1" name="Item" totalsRowLabel="Total"/><tableColumn id="2" name="Price"/><tableColumn id="3" name="Qty" totalsRowFunction="sum"/><tableColumn id="4" name="Total" totalsRowFunction="custom"><calculatedColumnFormula>Sales[[#This Row],[Price]]*Sales[[#This Row],[Qty]]</calculatedColumnFormula><totalsRowFormula>SUBTOTAL(109,Sales[Total])*2</totalsRowFormula></tableColumn>'
    );
    const xml = output['xl/worksheets/sheet1.xml'];
    expect(xml).toContain(
      '<c r="D2"><f>Sales[[#This Row],[Price]]*Sales[[#This Row],[Qty]]</f></c>'
    );
    expect(xml).toContain(
      '<c r="D3"><f>Sales[[#This Row],[Price]]*Sales[[#This Row],[Qty]]</f></c>'
    );
    expect(xml).toContain('<c r="D4"><f>SUBTOTAL(109,Sales[Total])*2</f></c>');
    expect(xml).toContain('<c r="C4"><f>SUBTOTAL(109,Sales[Qty])</f></c>');
    expect(XMLValidator.validate(output['xl/tables/table1.xml'])).toBe(true);
  });

  it('keeps cells that already hold a value and the data it was given', () => {
    const rows = data();
    rows[2][3] = 99;
    rows[3][3] = 'manual';
    const xml = files(
      write([
        {
          data: rows,
          tables: [
            table('A1:D4', {
              name: 'Sales',
              calculatedColumns: { Total: '[@Price]*2' },
              totalsRow: { Total: { formula: 'SUM([Total])' } },
            }),
          ],
        },
      ])
    )['xl/worksheets/sheet1.xml'];
    expect(xml).toContain('<c r="D3"><v>99</v></c>');
    expect(xml).toContain('<c r="D4" t="inlineStr"><is><t>manual</t></is></c>');
    expect(rows[1][3]).toBeUndefined();
  });

  it('reads them back and keeps them through a Workbook', () => {
    const once = write([sheet()]);
    const parsed = parseExcel(once).sheets[0].tables;
    expect(parsed).toEqual([
      {
        range: 'A1:D4',
        name: 'Sales',
        calculatedColumns: { Total: 'Sales[[#This Row],[Price]]*Sales[[#This Row],[Qty]]' },
        totalsRow: {
          Item: { label: 'Total' },
          Qty: 'sum',
          Total: { formula: 'SUBTOTAL(109,Sales[Total])*2' },
        },
      },
    ]);
    const twice = Workbook.fromBuffer(once).toBuffer();
    expect(files(twice)['xl/tables/table1.xml']).toBe(files(once)['xl/tables/table1.xml']);
    expect(Workbook.fromBuffer(once).getTables('Sheet1')[0].calculatedColumns).toEqual(
      parsed?.[0].calculatedColumns
    );
  });

  it('shifts the formulas a Workbook keeps when rows move', () => {
    const workbook = Workbook.create();
    workbook.addSheet('S', [['A', 'B'], [1, 2], [3, 4], []]);
    workbook.addSheet('Other', [[5]]);
    workbook.addTable('S', 'A1:B4', {
      name: 'T',
      calculatedColumns: { B: '[@A]*$F$9+Other!A1' },
      totalsRow: { A: { formula: 'SUM([A])+$F$9' }, B: 'max' },
    });
    workbook.insertRows('S', 0, 1);
    workbook.insertRows('Other', 0, 2);
    expect(workbook.getTables('S')).toEqual([
      {
        range: 'A2:B5',
        name: 'T',
        calculatedColumns: { B: '[@A]*$F$10+Other!A3' },
        totalsRow: { A: { formula: 'SUM([A])+$F$10' }, B: 'max' },
      },
    ]);
  });

  it.each([
    [{ calculatedColumns: { Nope: '1' } }, 'Table "Sales" has no column "Nope"'],
    [{ totalsRow: { Nope: { formula: '1' } } }, 'Table "Sales" has no column "Nope"'],
  ])('refuses %j', (options, message) => {
    expect(() =>
      write([{ data: data(), tables: [table('A1:D4', { name: 'Sales', ...options })] }])
    ).toThrow(message);
  });

  it.each([
    [
      { calculatedColumns: 'x' },
      'calculatedColumns of table "T" must map column names to formulas',
    ],
    [{ calculatedColumns: null }, 'calculatedColumns of table "T"'],
    [{ calculatedColumns: { A: ' ' } }, 'calculatedColumns of table "T"'],
    [{ totalsRow: { A: { formula: '' } } }, 'Totals for column "A" of table "T" must be'],
    [{ totalsRow: { A: { formula: 3 } } }, '{ label } or { formula }'],
  ])('table() rejects %j', (options, message) => {
    expect(() => table('A1:D4', { name: 'T', ...(options as object) })).toThrow(message);
  });
});

describe('tableStyle()', () => {
  it('keeps the elements it is given', () => {
    const part = tableStyle('Brand Blue', { headerRow: { bold: true }, totalRow: undefined });
    expect(part.kind).toBe('tableStyle');
    expect(part.name).toBe('Brand Blue');
    expect(part.elements).toEqual({ headerRow: { bold: true } });
  });

  it.each([
    ['', {}, 'Invalid table style name ""'],
    [' ', {}, 'Invalid table style name'],
    ['x'.repeat(256), {}, 'Invalid table style name'],
    ['None', {}, 'Invalid table style name "None"'],
    ['TableStyleMedium2', {}, 'Invalid table style name "TableStyleMedium2"'],
    ['tablestylelight99', {}, 'Invalid table style name'],
    [5, {}, 'Invalid table style name "5"'],
    ['S', null, 'Table style "S" needs an object of elements'],
    ['S', [], 'Table style "S" needs an object of elements'],
    ['S', { header: {} }, 'Unknown element "header" in table style "S"'],
    ['S', { headerRow: 'bold' }, 'headerRow of table style "S" must be an object of style fields'],
    ['S', { headerRow: [] }, 'must be an object of style fields'],
    [
      'S',
      { headerRow: { fontSize: 12 } },
      'Unknown field "fontSize" in headerRow of table style "S"',
    ],
    ['S', { headerRow: { color: 'red' } }, 'Invalid colour "red"'],
    ['S', { headerRow: { background: '#12' } }, 'Invalid colour "#12"'],
    [
      'S',
      { headerRow: { border: { inside: 'thin' } } },
      'Unknown border side "inside" in headerRow',
    ],
    ['S', { headerRow: { border: 'wavy' } }, 'Invalid border style "wavy" in headerRow'],
    ['S', { headerRow: { border: { left: {} } } }, 'Invalid border style "{}"'],
    ['S', { headerRow: { border: { left: { style: 'thin', color: 'x' } } } }, 'Invalid colour "x"'],
  ])('rejects %j %j', (name, elements, message) => {
    expect(() => tableStyle(name as string, elements as TableStyleElements)).toThrow(message);
  });
});

describe('custom table styles', () => {
  const sheet = (style: string): ExcelData => ({
    data: [
      ['A', 'B'],
      [1, 2],
    ],
    tables: [table('A1:B2', { name: 'T', style })],
  });

  it('writes the style, its dxfs and the table that uses it', () => {
    const output = files(
      new ExcelWriter({
        tableStyles: [tableStyle('Brand', brand), tableStyle('Empty', {})],
      }).createWorkbookBuffer([
        {
          ...sheet('brand'),
          conditionalFormats: [
            {
              type: 'expression',
              range: 'A2',
              formula: 'A2>1',
              style: { background: '#DDEBF7' },
            },
          ],
        },
      ])
    );
    const styles = output['xl/styles.xml'];
    expect(styles).toContain(
      '<dxfs count="7">\n    <dxf><border><top style="thin"><color rgb="FF000000"/></top><bottom style="thin"><color rgb="FF000000"/></bottom><horizontal style="thin"><color rgb="FFD9D9D9"/></horizontal></border></dxf>\n    <dxf><font><b/><color rgb="FFFFFFFF"/></font><fill><patternFill><bgColor rgb="FF1F4E79"/></patternFill></fill></dxf>\n    <dxf><font><b/><i/><strike/><u/></font><border><top style="double"><color rgb="FF000000"/></top></border></dxf>\n    <dxf><border><left style="medium"><color rgb="FF000000"/></left><right style="medium"><color rgb="FF000000"/></right><top style="medium"><color rgb="FF000000"/></top><bottom style="medium"><color rgb="FF000000"/></bottom></border></dxf>\n    <dxf><border><left style="thin"><color rgb="FF000000"/></left><right style="thin"><color rgb="FF000000"/></right><top style="thin"><color rgb="FF000000"/></top><bottom style="thin"><color rgb="FF000000"/></bottom></border></dxf>\n    <dxf><fill><patternFill><bgColor rgb="FFDDEBF7"/></patternFill></fill></dxf>\n    <dxf><border><left style="dashed"><color rgb="FF00FF00"/></left><right style="dashed"><color rgb="FF00FF00"/></right><top style="dashed"><color rgb="FF00FF00"/></top><bottom style="dashed"><color rgb="FF00FF00"/></bottom></border></dxf>\n  </dxfs>'
    );
    expect(styles).toContain(
      '<tableStyles count="2" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"><tableStyle name="Brand" pivot="0" count="7"><tableStyleElement type="wholeTable" dxfId="0"/><tableStyleElement type="headerRow" dxfId="1"/><tableStyleElement type="totalRow" dxfId="2"/><tableStyleElement type="firstColumn" dxfId="3"/><tableStyleElement type="lastColumn" dxfId="4"/><tableStyleElement type="firstRowStripe" dxfId="5"/><tableStyleElement type="secondRowStripe" dxfId="6"/></tableStyle><tableStyle name="Empty" pivot="0" count="0"></tableStyle></tableStyles>'
    );
    expect(output['xl/worksheets/sheet1.xml']).toContain('<cfRule type="expression" dxfId="5"');
    expect(output['xl/tables/table1.xml']).toContain('<tableStyleInfo name="brand" ');
    expect(XMLValidator.validate(styles)).toBe(true);
  });

  it("writes 'none' without a style name", () => {
    expect(files(write([sheet('none')]))['xl/tables/table1.xml']).toContain(
      '<tableStyleInfo showFirstColumn="0"'
    );
  });

  it('leaves styles.xml as it was without table styles', () => {
    expect(files(write([sheet('TableStyleLight1')], []))['xl/styles.xml']).toBe(
      files(write([sheet('TableStyleLight1')]))['xl/styles.xml']
    );
  });

  it.each([
    [[], 'Fancy', 'Table "T" uses table style "Fancy", which is not built in'],
    [[tableStyle('Other', {})], 'Fancy', "add tableStyle('Fancy', ...) to the tableStyles option"],
  ])('refuses a style it does not know', (styles, name, message) => {
    expect(() => write([sheet(name)], styles)).toThrow(message);
  });

  it('refuses two styles with one name and entries made another way', () => {
    expect(() => write([sheet('A')], [tableStyle('A', {}), tableStyle('a', {})])).toThrow(
      'Two table styles are named "a"'
    );
    expect(() =>
      write([sheet('A')], [tableStyle('A', {}), { kind: 'other' } as unknown as TableStylePart])
    ).toThrow('Create each entry of tableStyles with tableStyle()');
    expect(() => write([sheet('A')], ['A' as unknown as TableStylePart])).toThrow(
      'Create tableStyle with tableStyle() from excel-bridge'
    );
    const fake = { ...tableStyle('A', {}) };
    expect(() =>
      new ExcelWriter({
        tableStyles: { length: 1, 0: fake } as unknown as TableStylePart[],
      }).createWorkbookBuffer([{ data: [] }])
    ).toThrow('tableStyles must be an array of tableStyle()');
  });

  it('reads the definitions and the style names back', () => {
    const parsed = parseExcel(write([sheet('Brand')], [tableStyle('Brand', brand)]));
    expect(parsed.sheets[0].tables?.[0].style).toBe('Brand');
    expect(parsed.tableStyles).toEqual([
      {
        name: 'Brand',
        elements: {
          wholeTable: {
            border: {
              top: { style: 'thin' },
              bottom: { style: 'thin' },
              horizontal: { style: 'thin', color: '#D9D9D9' },
            },
          },
          headerRow: { bold: true, color: '#FFFFFF', background: '#1F4E79' },
          totalRow: {
            bold: true,
            italic: true,
            underline: true,
            strike: true,
            border: { top: { style: 'double' } },
          },
          firstColumn: {
            border: Object.fromEntries(
              ['left', 'right', 'top', 'bottom'].map(side => [side, { style: 'medium' }])
            ),
          },
          lastColumn: {
            border: Object.fromEntries(
              ['left', 'right', 'top', 'bottom'].map(side => [side, { style: 'thin' }])
            ),
          },
          firstRowStripe: { background: '#DDEBF7' },
          secondRowStripe: {
            border: Object.fromEntries(
              ['left', 'right', 'top', 'bottom'].map(side => [
                side,
                { style: 'dashed', color: '#00FF00' },
              ])
            ),
          },
        },
      },
    ]);
    expect(
      parseWithOptions(write([sheet('Brand')], [tableStyle('Brand', brand)]))
    ).not.toHaveProperty('tableStyles');
  });

  it('reads styles written by Excel', () => {
    const styles = `<?xml version="1.0"?><styleSheet xmlns="${SPREADSHEET_NS}"><dxfs count="3"><dxf><font><b val="0"/><color theme="1"/></font><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill><border><left style="none"/><vertical style="hair"><color rgb="FF000000"/></vertical></border></dxf><dxf/><dxf><fill><patternFill/></fill></dxf></dxfs><tableStyles count="5"><tableStyle name="Excel Style" pivot="0" count="4"><tableStyleElement type="wholeTable" dxfId="0"/><tableStyleElement type="headerRow"/><tableStyleElement type="pageFieldLabels" dxfId="1"/><tableStyleElement type="firstRowStripe" size="2" dxfId="2"/></tableStyle><tableStyle name="Pivot Only" table="0"/><tableStyle name="TableStyleMedium2"/><tableStyle name=" "/><tableStyle/></tableStyles></styleSheet>`;
    const theme = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme><a:dk1><a:sysClr lastClr="000000"/></a:dk1><a:lt1><a:sysClr lastClr="FFFFFF"/></a:lt1></a:clrScheme></a:themeElements></a:theme>`;
    const parsed = parseExcel(
      buildXlsx('<sheetData/>', { 'xl/theme/theme1.xml': strToU8(theme) }, { styles })
    );
    expect(parsed.tableStyles).toEqual([
      {
        name: 'Excel Style',
        elements: {
          wholeTable: {
            color: '#000000',
            background: '#00FF00',
            border: { vertical: { style: 'hair' } },
          },
          headerRow: {},
          firstRowStripe: {},
        },
      },
    ]);
  });

  const foreignTable = (info: string) =>
    buildXlsx(
      `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c></row></sheetData><tableParts><tablePart r:id="rId1"/></tableParts>`,
      {
        'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
          `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>`
        ),
        'xl/tables/table1.xml': strToU8(
          `<table xmlns="${SPREADSHEET_NS}" id="1" name="T" displayName="T" ref="A1:A2" totalsRowCount="1"><tableColumns count="1"><tableColumn id="1" name="A" totalsRowFunction="custom"><totalsRowFormula></totalsRowFormula></tableColumn></tableColumns>${info}</table>`
        ),
      }
    );

  it.each([
    ['<tableStyleInfo name="TableStyleMedium2"/>', undefined],
    ['<tableStyleInfo name="TableStyleMedium99"/>', undefined],
    ['<tableStyleInfo name=""/>', undefined],
    ['<tableStyleInfo/>', 'none'],
    ['', 'none'],
    ['<tableStyleInfo name="TableStyleDark3"/>', 'TableStyleDark3'],
    ['<tableStyleInfo name="Brand"/>', 'Brand'],
  ])('reads the style of %s', (info, style) => {
    expect(parseExcel(foreignTable(info)).sheets[0].tables?.[0].style).toBe(style);
  });
});

describe('custom table styles in a Workbook', () => {
  const styled = () =>
    write(
      [
        {
          data: [
            ['A', 'B'],
            [1, 2],
          ],
          tables: [table('A1:B2', { name: 'T', style: 'Brand' })],
        },
      ],
      [tableStyle('Brand', brand), tableStyle('Spare', { headerRow: { italic: true } })]
    );

  it('keeps the styles byte for byte', () => {
    const once = styled();
    const twice = Workbook.fromBuffer(once).toBuffer();
    expect(files(twice)['xl/styles.xml']).toBe(files(once)['xl/styles.xml']);
    expect(files(twice)['xl/tables/table1.xml']).toBe(files(once)['xl/tables/table1.xml']);
  });

  it('gets, sets and removes styles', () => {
    const workbook = Workbook.fromBuffer(styled());
    expect(workbook.getTableStyles().map(style => style.name)).toEqual(['Brand', 'Spare']);
    const copy = workbook.getTableStyles()[0];
    (copy.elements.headerRow as { bold?: boolean }).bold = false;
    expect(workbook.getTableStyles()[0].elements.headerRow?.bold).toBe(true);

    workbook.setTableStyle('spare', { headerRow: { bold: true } });
    expect(workbook.getTableStyles()).toEqual([
      expect.objectContaining({ name: 'Brand' }),
      { name: 'spare', elements: { headerRow: { bold: true } } },
    ]);
    expect(() => workbook.setTableStyle('Bad', { headerRow: { color: 'x' } })).toThrow(
      'Invalid colour'
    );
    expect(() => workbook.removeTableStyle('BRAND')).toThrow(
      'Table "T" uses table style "BRAND": change its style first'
    );
    workbook.removeTableStyle('Spare');
    expect(workbook.getTableStyles().map(style => style.name)).toEqual(['Brand']);
    expect(parseExcel(workbook.toBuffer()).tableStyles?.map(style => style.name)).toEqual([
      'Brand',
    ]);
  });

  it('lets toBuffer options add or replace styles', () => {
    const workbook = Workbook.fromBuffer(styled());
    const output = parseExcel(
      workbook.toBuffer({
        tableStyles: [tableStyle('brand', { headerRow: { italic: true } }), tableStyle('New', {})],
      })
    );
    expect(output.tableStyles).toEqual([
      { name: 'Spare', elements: { headerRow: { italic: true } } },
      { name: 'brand', elements: { headerRow: { italic: true } } },
      { name: 'New', elements: {} },
    ]);
  });

  it('turns a style the file does not define into none and adds tables with custom styles', () => {
    const bytes = styled();
    const entries = files(bytes);
    const stripped = entries['xl/styles.xml'].replace(/<tableStyles[\s\S]*<\/tableStyles>/, '');
    const workbook = Workbook.fromBuffer(buildXlsx('<sheetData/>', {}, { styles: stripped }));
    expect(workbook.getTableStyles()).toEqual([]);

    const unzipped = unzipSync(bytes);
    unzipped['xl/styles.xml'] = strToU8(stripped);
    const reloaded = Workbook.fromBuffer(zipSync(unzipped));
    expect(reloaded.getTables('Sheet1')[0].style).toBe('none');

    reloaded.setTableStyle('Mine', { headerRow: { bold: true } });
    reloaded.addSheet('More', [['X'], [1]]);
    reloaded.addTable('More', 'A1:A2', { name: 'Mine', style: 'Mine' });
    expect(parseExcel(reloaded.toBuffer()).sheets[1].tables?.[0].style).toBe('Mine');
  });
});
