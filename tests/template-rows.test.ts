import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import { ExcelBridgeError, fillTemplate, parseExcel, patchWorkbook } from '../src';
import { REL_NS, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';
import { cellAt, fixture } from './helpers/read';

const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X14_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM_NS = 'http://schemas.microsoft.com/office/excel/2006/main';

const text = (bytes: Uint8Array, path: string) => strFromU8(unzipSync(bytes)[path]);

const sheetData = (bytes: Uint8Array, path = 'xl/worksheets/sheet1.xml') =>
  /<(?:x:)?sheetData>[\s\S]*<\/(?:x:)?sheetData>/.exec(text(bytes, path))?.[0];

const expectWellFormed = (bytes: Uint8Array) => {
  for (const [path, content] of Object.entries(unzipSync(bytes))) {
    if (/\.(xml|rels|vml)$/.test(path)) {
      expect(XMLValidator.validate(strFromU8(content)), path).toBe(true);
    }
  }
};

const inline = (ref: string, value: string, style?: string) =>
  `<c r="${ref}"${style ? ` s="${style}"` : ''} t="inlineStr"><is><t>${value}</t></is></c>`;

interface BookSheet {
  name: string;
  body: string;
  root?: string;
}

const book = (
  sheets: BookSheet[],
  extra: Record<string, string> = {},
  workbookTail = ''
): Uint8Array =>
  zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="${REL_NS}"/>`),
    'xl/workbook.xml': strToU8(
      `<?xml version="1.0"?><workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets>${sheets
        .map(
          ({ name }, index) =>
            `<sheet name="${name.replace(/'/g, '&apos;')}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`
        )
        .join('')}</sheets>${workbookTail}</workbook>`
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      `<?xml version="1.0"?><Relationships xmlns="${REL_NS}">${sheets
        .map(
          (_, index) =>
            `<Relationship Id="rId${index + 1}" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`
        )
        .join(
          ''
        )}<Relationship Id="rId99" Type="${OFFICE_REL_NS}/calcChain" Target="calcChain.xml"/></Relationships>`
    ),
    'xl/calcChain.xml': strToU8('<?xml version="1.0"?><calcChain/>'),
    ...Object.fromEntries(
      sheets.map(({ body, root }, index) => [
        `xl/worksheets/sheet${index + 1}.xml`,
        strToU8(
          `<?xml version="1.0"?>${root ?? `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">`}${body}${root ? '</x:worksheet>' : '</worksheet>'}`
        ),
      ])
    ),
    ...Object.fromEntries(Object.entries(extra).map(([path, xml]) => [path, strToU8(xml)])),
  });

const expectCode = (action: () => unknown, code: string, message: RegExp) => {
  try {
    action();
  } catch (error) {
    expect(error).toBeInstanceOf(ExcelBridgeError);
    expect((error as ExcelBridgeError).code).toBe(code);
    expect((error as Error).message).toMatch(message);
    return;
  }
  throw new Error(`expected ${code}`);
};

describe('fillTemplate with insertRows on an ExcelJS invoice', () => {
  const lines = [
    ['Laptop', 2, 999.99],
    ['Dock', 2, 149.5],
    ['Cable', 5, 9.9],
  ];
  const filled = () =>
    fillTemplate(
      fixture('exceljs-template.xlsx'),
      { number: 'INV-7', customer: 'Acme', lines },
      { insertRows: true }
    );

  it('repeats the styled template row and pushes the rest of the sheet down', () => {
    const output = filled();
    const xml = text(output, 'xl/worksheets/sheet2.xml');
    expect(xml).toContain(
      '<row r="6" ht="20" customHeight="1" spans="1:6" x14ac:dyDescent="0.25"><c r="A6" t="inlineStr"><is><t>Dock</t></is></c><c r="B6" s="2"><v>2</v></c><c r="C6" s="3"><v>149.5</v></c><c r="D6" s="4"><f>B6*C6</f></c><c r="E6" t="s"><v>10</v></c><c r="F6"/></row>'
    );
    expect(xml).toContain('<c r="D9" s="4"><f>SUM(D5:D7)</f></c>');
    expect(xml).toContain('<c r="D10"><f>D9*0.2</f></c>');
    expect(xml).toContain('<c r="D11"><f>D9+D10</f></c>');
    expect(xml).toContain('<dimension ref="A1:F14"/>');
    expect(xml).toContain(
      '<pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/>'
    );
    expect(xml).toContain(
      '<mergeCells count="5"><mergeCell ref="A1:D1"/><mergeCell ref="E5:F5"/><mergeCell ref="A13:C13"/><mergeCell ref="E6:F6"/><mergeCell ref="E7:F7"/></mergeCells>'
    );
    expect(xml).toContain('<conditionalFormatting sqref="D5:D7">');
    expect(xml).toContain('<formula>$D5&gt;1000</formula>');
    expect(xml).toContain('sqref="B5:B7"><formula1>1</formula1>');
    expect(xml).toContain('sqref="E5:E7"><formula1>Lists!$A$1:$A$3</formula1>');
    expect(xml).toContain('<hyperlink ref="A14" r:id="rId1" location="#\'Invoice\'!D9"/>');
    expect(xml).toContain('<hyperlink ref="B14" r:id="rId2"/>');

    const sheet = parseExcel(output).sheets[1];
    expect(cellAt(sheet, 'A1')?.value).toBe('Invoice INV-7');
    expect(cellAt(sheet, 'A7')?.value).toBe('Cable');
    expect(cellAt(sheet, 'C7')?.value).toBe(9.9);
    expect(cellAt(sheet, 'A9')?.value).toBe('Total');
    expect(sheet.styles?.['6-2']).toEqual(sheet.styles?.['4-2']);
    expect(sheet.rowHeights).toEqual({ 4: 20, 5: 20, 6: 20 });
    expectWellFormed(output);
  });

  it('grows the table, moves the image, the note and the names below the template row', () => {
    const output = filled();
    expect(text(output, 'xl/tables/table1.xml')).toContain('ref="A4:D7"');
    expect(text(output, 'xl/tables/table1.xml')).toContain('<autoFilter ref="A4:D7">');
    expect(text(output, 'xl/drawings/drawing1.xml').match(/<xdr:row>\d+<\/xdr:row>/g)).toEqual([
      '<xdr:row>0</xdr:row>',
      '<xdr:row>3</xdr:row>',
      '<xdr:row>15</xdr:row>',
    ]);
    expect(text(output, 'xl/comments2.xml')).toContain('<comment ref="D9" authorId="0">');
    expect(text(output, 'xl/drawings/vmlDrawing2.vml')).toContain(
      '<x:Anchor>4, 6, 7, 14, 6, 2, 11, 16</x:Anchor>'
    );
    expect(text(output, 'xl/drawings/vmlDrawing2.vml')).toContain('<x:Row>8</x:Row>');
    const workbook = text(output, 'xl/workbook.xml');
    expect(workbook).toContain('<definedName name="InvoiceTotal">Invoice!$D$9</definedName>');
    expect(workbook).toContain(
      '<definedName name="_xlnm.Print_Area" localSheetId="1">\'Invoice\'!$A1:$G18</definedName>'
    );
    expect(workbook).toContain('<calcPr fullCalcOnLoad="1" calcId="171027"/>');
  });

  it('shifts the formulas of other sheets that read the template sheet', () => {
    const output = filled();
    const summary = text(output, 'xl/worksheets/sheet3.xml');
    expect(summary).toContain('<f>Invoice!D9</f>');
    expect(summary).toContain('<f>SUM(Invoice!D5:D7)</f>');
    expect(summary).toContain('<f>COUNTA(Invoice!A5:A7)</f>');
    const original = fixture('exceljs-template.xlsx');
    expect(text(output, 'xl/worksheets/sheet1.xml')).toBe(
      text(original, 'xl/worksheets/sheet1.xml')
    );
    expect(unzipSync(output)['xl/media/image1.png']).toEqual(
      unzipSync(original)['xl/media/image1.png']
    );
  });

  it('keeps overwriting rows without insertRows', () => {
    const output = fillTemplate(fixture('exceljs-template.xlsx'), { lines });
    const xml = text(output, 'xl/worksheets/sheet2.xml');
    expect(xml).toContain('<c r="A7" s="5" t="inlineStr"><is><t>Cable</t></is></c>');
    expect(xml).toContain('<f>SUM(D5:D5)</f>');
    expect(text(output, 'xl/tables/table1.xml')).toContain('ref="A4:D5"');
  });
});

describe('fillTemplate with insertRows on a hucre chart', () => {
  it('grows the chart series and moves the chart below the data', () => {
    const output = fillTemplate(
      fixture('hucre-chart-template.xlsx'),
      {
        sales: [
          ['Jan', 10],
          ['Feb', 20],
          ['Mar', 30],
        ],
      },
      { insertRows: true }
    );
    for (const chart of ['xl/charts/chart1.xml', 'xl/charts/chart2.xml']) {
      expect(text(output, chart).match(/<c:f>[^<]*<\/c:f>/g)).toEqual([
        '<c:f>Sales!A2:A4</c:f>',
        '<c:f>Sales!B2:B4</c:f>',
      ]);
    }
    expect(text(output, 'xl/drawings/drawing1.xml').match(/<xdr:row>\d+<\/xdr:row>/g)).toEqual([
      '<xdr:row>7</xdr:row>',
      '<xdr:row>22</xdr:row>',
      '<xdr:row>0</xdr:row>',
      '<xdr:row>3</xdr:row>',
    ]);
    expect(sheetData(output)).toBe(
      '<sheetData><row r="1"><c r="A1" t="s" s="1"><v>0</v></c><c r="B1" t="s" s="1"><v>1</v></c></row>' +
        '<row r="2"><c r="A2" t="inlineStr"><is><t>Jan</t></is></c><c r="B2" s="2"><v>10</v></c></row>' +
        '<row r="3"><c r="A3" t="inlineStr"><is><t>Feb</t></is></c><c r="B3" s="2"><v>20</v></c></row>' +
        '<row r="4"><c r="A4" t="inlineStr"><is><t>Mar</t></is></c><c r="B4" s="2"><v>30</v></c></row>' +
        '<row r="6"><c r="A6" t="s" s="3"><v>3</v></c><c r="B6"><f>SUM(B2:B4)</f></c></row></sheetData>'
    );
    expectWellFormed(output);
  });
});

describe('fillTemplate blocks that insert rows', () => {
  it('repeats inline placeholders, clears short blocks and pushes later placeholders', () => {
    const template = buildXlsx(
      `<sheetData><row r="1">${inline('A1', '{{left}}', '1')}${inline('C1', '{{right}}', '2')}${inline('E1', 'Note {{note}}')}</row><row r="3">${inline('A3', '{{footer}}')}</row></sheetData>`
    );
    const output = fillTemplate(
      template,
      { left: [['a'], ['b'], ['c']], right: [['x'], ['y']], note: 'N', footer: 'F' },
      { insertRows: true }
    );
    expect(sheetData(output)).toBe(
      `<sheetData><row r="1">${inline('A1', 'a', '1')}${inline('C1', 'x', '2')}${inline('E1', 'Note N')}</row>` +
        `<row r="2">${inline('A2', 'b', '1')}${inline('C2', 'y', '2')}${inline('E2', 'Note N')}</row>` +
        `<row r="3">${inline('A3', 'c', '1')}<c r="C3" s="2"/>${inline('E3', 'Note N')}</row>` +
        `<row r="5">${inline('A5', 'F')}</row></sheetData>`
    );
  });

  it('grows two template rows and maps every placeholder to its new row', () => {
    const template = buildXlsx(
      `<sheetData><row r="1">${inline('A1', '{{first}}')}</row><row r="2">${inline('A2', 'between')}</row><row r="3">${inline('A3', '{{second}}')}</row><row r="4"><c r="A4"><f>SUM(A1:A1)+SUM(A3:A3)</f></c></row></sheetData>`
    );
    const output = fillTemplate(
      template,
      { first: [[1], [2], [3]], second: [[4], [5]] },
      { insertRows: true }
    );
    expect(sheetData(output)).toBe(
      '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>' +
        `<row r="4">${inline('A4', 'between')}</row>` +
        '<row r="5"><c r="A5"><v>4</v></c></row><row r="6"><c r="A6"><v>5</v></c></row>' +
        '<row r="7"><c r="A7"><f>SUM(A1:A3)+SUM(A5:A6)</f></c></row></sheetData>'
    );
  });

  it('inserts nothing for a block of one row or none', () => {
    const template = buildXlsx(
      `<sheetData><row r="1">${inline('A1', '{{rows}}', '1')}</row><row r="2">${inline('A2', 'end')}</row></sheetData>`
    );
    expect(sheetData(fillTemplate(template, { rows: [['only']] }, { insertRows: true }))).toBe(
      `<sheetData><row r="1">${inline('A1', 'only', '1')}</row><row r="2">${inline('A2', 'end')}</row></sheetData>`
    );
    expect(sheetData(fillTemplate(template, { rows: [] }, { insertRows: true }))).toBe(
      `<sheetData><row r="1"><c r="A1" s="1"/></row><row r="2">${inline('A2', 'end')}</row></sheetData>`
    );
  });

  it('lets a longer block row take a cell that a repeated placeholder would fill', () => {
    const template = buildXlsx(
      `<sheetData><row r="1">${inline('A1', '{{rows}}')}${inline('C1', '{{note}}')}</row></sheetData>`
    );
    const output = fillTemplate(
      template,
      { rows: [['a'], ['b', 'x', 'y']], note: 'N' },
      { insertRows: true }
    );
    expect(sheetData(output)).toBe(
      `<sheetData><row r="1">${inline('A1', 'a')}${inline('C1', 'N')}</row>` +
        `<row r="2">${inline('A2', 'b')}${inline('B2', 'x')}${inline('C2', 'y')}</row></sheetData>`
    );
  });

  it('still refuses two placeholders in the same cell', () => {
    const template = buildXlsx(
      `<sheetData><row r="3">${inline('A3', '{{rows}}')}${inline('B3', '{{other}}')}</row></sheetData>`
    );
    expect(() =>
      fillTemplate(template, { rows: [['a', 'b'], ['c']], other: 1 }, { insertRows: true })
    ).toThrow(/Two placeholders fill S!B3/);
  });

  it('refuses to push rows past the last row of the sheet', () => {
    const template = buildXlsx(
      `<sheetData><row r="1">${inline('A1', '{{rows}}')}</row><row r="1048576"><c r="A1048576"><v>1</v></c></row></sheetData>`
    );
    expectCode(
      () => fillTemplate(template, { rows: [[1], [2]] }, { insertRows: true }),
      'INVALID_INPUT',
      /Copying row 1 of "S" would push cells past row 1048576, the last one/
    );
  });

  it('refuses to copy an array formula that spans several cells', () => {
    const template = buildXlsx(
      `<sheetData><row r="1">${inline('A1', '{{rows}}')}<c r="B1"><f t="array" ref="B1:C1">A1:A2</f><v>0</v></c><c r="C1"><v>0</v></c></row></sheetData>`
    );
    expectCode(
      () => fillTemplate(template, { rows: [[1], [2]] }, { insertRows: true }),
      'UNSUPPORTED',
      /S!B1 holds an array formula or data table over several cells/
    );
  });
});

describe('row copies in the raw sheet XML', () => {
  const kitchenSink = `<x:worksheet xmlns:x="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:x14="${X14_NS}" xmlns:xm="${XM_NS}">`;
  const body =
    '<x:dimension ref="A1:E6"/><x:sheetData>' +
    '<x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>Head</x:t></x:is></x:c></x:row>' +
    '<x:row r="2" ht="18" customHeight="1"><x:c r="A2" s="1" t="inlineStr"><x:is><x:t>{{rows}}</x:t></x:is></x:c><x:c r="B2" s="2"/><x:c r="C2"><x:f>B2*2</x:f><x:v>0</x:v></x:c><x:c r="D2" t="str"><x:f t="array" ref="D2">UPPER(A2)</x:f><x:v>X</x:v></x:c></x:row>' +
    '<x:row><x:c><x:v>7</x:v></x:c></x:row>' +
    '<x:row r="5"><x:c r="A5"><x:f>SUM(C2:C2)</x:f></x:c><x:c r="B5"><x:f t="array" ref="B5:B6">C2:C3</x:f></x:c></x:row>' +
    '<x:row r="6"><x:c r="B6"/></x:row>' +
    '</x:sheetData>' +
    '<x:protectedRanges><x:protectedRange name="p" sqref="A2:B3"/></x:protectedRanges>' +
    '<x:autoFilter ref="A1:D2"><x:sortState ref="A2:D2"><x:sortCondition ref="A2:A2"/></x:sortState></x:autoFilter>' +
    '<x:mergeCells count="1"><x:mergeCell ref="E2:F2"/></x:mergeCells>' +
    '<x:conditionalFormatting sqref="C2"><x:cfRule type="expression" priority="1"><x:formula>C2&gt;$A$5</x:formula></x:cfRule></x:conditionalFormatting>' +
    '<x:conditionalFormatting sqref="A5:A6"><x:cfRule type="expression" priority="2"><x:formula>SUM($C$2:$C2)&gt;0</x:formula></x:cfRule></x:conditionalFormatting>' +
    '<x:dataValidations count="1"><x:dataValidation type="custom" sqref="B2 B5"><x:formula1>B2&lt;=SUM($B$1:$B$2)</x:formula1></x:dataValidation></x:dataValidations>' +
    '<x:hyperlinks><x:hyperlink ref="A5" location="Data!A5"/><x:hyperlink ref="A1" location="Elsewhere"/></x:hyperlinks>' +
    '<x:rowBreaks count="1" manualBreakCount="1"><x:brk id="3" max="16383" man="1"/></x:rowBreaks>' +
    '<x:colBreaks count="1" manualBreakCount="1"><x:brk id="3" max="1048575" man="1"/></x:colBreaks>' +
    '<x:ignoredErrors><x:ignoredError sqref="C2:C5" numberStoredAsText="1"/></x:ignoredErrors>' +
    '<x:extLst><x:ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" id="{1}"><xm:f>$C2&gt;Data!$A$5</xm:f></x14:cfRule><xm:sqref>C2</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></x:ext>' +
    '<x:ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A2</xm:sqref></x14:dataValidation></x14:dataValidations></x:ext>' +
    '<x:ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!B2:C2</xm:f><xm:sqref>E2</xm:sqref></x14:sparkline><x14:sparkline><xm:f>Data!C2:C5</xm:f><xm:sqref>E5</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></x:ext></x:extLst>';

  const output = () =>
    fillTemplate(
      book([
        { name: 'Data', body, root: kitchenSink },
        { name: 'Lists', body: '<sheetData/>' },
      ]),
      {
        rows: [
          ['a', 1],
          ['b', 2],
          ['c', 3],
        ],
      },
      { insertRows: true }
    );

  it('copies cells, formulas and row attributes and renumbers the rows below', () => {
    expect(sheetData(output())).toBe(
      '<x:sheetData>' +
        '<x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>Head</x:t></x:is></x:c></x:row>' +
        '<x:row r="2" ht="18" customHeight="1"><x:c r="A2" s="1" t="inlineStr"><x:is><x:t>a</x:t></x:is></x:c><x:c r="B2" s="2"><x:v>1</x:v></x:c><x:c r="C2"><x:f>B2*2</x:f><x:v>0</x:v></x:c><x:c r="D2" t="str"><x:f t="array" ref="D2">UPPER(A2)</x:f><x:v>X</x:v></x:c></x:row>' +
        '<x:row r="3" ht="18" customHeight="1"><x:c r="A3" s="1" t="inlineStr"><x:is><x:t>b</x:t></x:is></x:c><x:c r="B3" s="2"><x:v>2</x:v></x:c><x:c r="C3"><x:f>B3*2</x:f></x:c><x:c r="D3"><x:f t="array" ref="D3">UPPER(A3)</x:f></x:c></x:row>' +
        '<x:row r="4" ht="18" customHeight="1"><x:c r="A4" s="1" t="inlineStr"><x:is><x:t>c</x:t></x:is></x:c><x:c r="B4" s="2"><x:v>3</x:v></x:c><x:c r="C4"><x:f>B4*2</x:f></x:c><x:c r="D4"><x:f t="array" ref="D4">UPPER(A4)</x:f></x:c></x:row>' +
        '<x:row r="5"><x:c><x:v>7</x:v></x:c></x:row>' +
        '<x:row r="7"><x:c r="A7"><x:f>SUM(C2:C4)</x:f></x:c><x:c r="B7"><x:f t="array" ref="B7:B8">C2:C5</x:f></x:c></x:row>' +
        '<x:row r="8"><x:c r="B8"/></x:row>' +
        '</x:sheetData>'
    );
  });

  it('grows or moves every range of the sheet', () => {
    const xml = text(output(), 'xl/worksheets/sheet1.xml');
    for (const expected of [
      '<x:dimension ref="A1:E8"/>',
      '<x:protectedRange name="p" sqref="A2:B5"/>',
      '<x:autoFilter ref="A1:D4"><x:sortState ref="A2:D4"><x:sortCondition ref="A2:A4"/></x:sortState></x:autoFilter>',
      '<x:mergeCells count="3"><x:mergeCell ref="E2:F2"/><x:mergeCell ref="E3:F3"/><x:mergeCell ref="E4:F4"/></x:mergeCells>',
      '<x:conditionalFormatting sqref="C2:C4"><x:cfRule type="expression" priority="1"><x:formula>C2&gt;$A$7</x:formula>',
      '<x:conditionalFormatting sqref="A7:A8"><x:cfRule type="expression" priority="2"><x:formula>SUM($C$2:$C4)&gt;0</x:formula>',
      '<x:dataValidation type="custom" sqref="B2:B4 B7"><x:formula1>B2&lt;=SUM($B$1:$B$2)</x:formula1>',
      '<x:hyperlink ref="A7" location="Data!A7"/><x:hyperlink ref="A1" location="Elsewhere"/>',
      '<x:rowBreaks count="1" manualBreakCount="1"><x:brk id="5" max="16383" man="1"/></x:rowBreaks>',
      '<x:colBreaks count="1" manualBreakCount="1"><x:brk id="3" max="1048575" man="1"/></x:colBreaks>',
      '<x:ignoredError sqref="C2:C7" numberStoredAsText="1"/>',
      '<xm:f>$C2&gt;Data!$A$7</xm:f></x14:cfRule><xm:sqref>C2:C4</xm:sqref>',
      '<xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A2:A4</xm:sqref>',
      '<x14:sparkline><xm:f>Data!B2:C2</xm:f><xm:sqref>E2</xm:sqref></x14:sparkline>',
      '<x14:sparkline><xm:f>Data!C2:C7</xm:f><xm:sqref>E7</xm:sqref></x14:sparkline>',
    ]) {
      expect(xml).toContain(expected);
    }
    expectWellFormed(output());
  });

  it('leaves a sheet that never names the edited sheet byte for byte', () => {
    expect(text(output(), 'xl/worksheets/sheet2.xml')).toBe(
      `<?xml version="1.0"?><worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetData/></worksheet>`
    );
  });
});

describe('shared formulas around copied rows', () => {
  const data =
    '<sheetData>' +
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B4" si="0">A1*2</f><v>2</v></c><c r="C1"><f t="shared" ref="C1:C4" si="1">A2</f><v>0</v></c></row>' +
    '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c><c r="C2"><f t="shared" si="1"/><v>0</v></c></row>' +
    '<row r="3"><c r="B3"><f t="shared" si="0"/><v>0</v></c><c r="C3"><f t="shared" si="1"/><v>0</v></c></row>' +
    '<row r="4"><c r="B4"><f t="shared" si="0"/><v>0</v></c><c r="C4"><f t="shared" si="1"/><v>0</v></c></row>' +
    '</sheetData>';
  const other =
    '<sheetData>' +
    '<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">Data!B1</f><v>0</v></c><c r="B1"><f t="shared" ref="B1:B2" si="1">Data!$Z$1+B5</f></c></row>' +
    '<row r="2"><c r="A2"><f t="shared" si="0"/></c><c r="B2"><f t="shared" si="1"/></c></row>' +
    '<row r="3"><c r="A3"><f t="shared" si="0"/></c></row>' +
    '</sheetData>';

  const patched = () =>
    patchWorkbook(
      book([
        { name: 'Data', body: data },
        { name: 'Other', body: other },
      ]),
      [{ sheet: 'Data', duplicateRow: 2 }]
    );

  it('keeps a group that still reads the same cells and unshares one that would not', () => {
    expect(sheetData(patched())).toBe(
      '<sheetData>' +
        '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B5" si="0">A1*2</f><v>2</v></c><c r="C1"><f>A2</f><v>0</v></c></row>' +
        '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c><c r="C2"><f>A4</f><v>0</v></c></row>' +
        '<row r="3"><c r="A3"><v>2</v></c><c r="B3"><f>A3*2</f></c><c r="C3"><f>A5</f></c></row>' +
        '<row r="4"><c r="B4"><f t="shared" si="0"/><v>0</v></c><c r="C4"><f>A5</f><v>0</v></c></row>' +
        '<row r="5"><c r="B5"><f t="shared" si="0"/><v>0</v></c><c r="C5"><f>A6</f><v>0</v></c></row>' +
        '</sheetData>'
    );
  });

  it('unshares a group of another sheet only when it reads moved cells', () => {
    expect(sheetData(patched(), 'xl/worksheets/sheet2.xml')).toBe(
      '<sheetData>' +
        '<row r="1"><c r="A1"><f>Data!B1</f><v>0</v></c><c r="B1"><f t="shared" ref="B1:B2" si="1">Data!$Z$1+B5</f></c></row>' +
        '<row r="2"><c r="A2"><f>Data!B2</f></c><c r="B2"><f t="shared" si="1"/></c></row>' +
        '<row r="3"><c r="A3"><f>Data!B4</f></c></row>' +
        '</sheetData>'
    );
  });
});

describe('patchWorkbook with duplicateRow', () => {
  const OTHER_PARTS = {
    'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="${OFFICE_REL_NS}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId4" Type="${OFFICE_REL_NS}/comments" Target="/xl/comments1.xml"/><Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/><Relationship Id="rId6" Type="${OFFICE_REL_NS}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
    'xl/tables/table1.xml': `<?xml version="1.0"?><table xmlns="${SPREADSHEET_NS}" id="1" name="T" displayName="T" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"><calculatedColumnFormula>A2*2+$A$5</calculatedColumnFormula></tableColumn></tableColumns></table>`,
    'xl/drawings/drawing1.xml':
      `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">` +
      '<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor editAs="twoCell"><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>2</xdr:row><xdr:rowOff>10</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>0</xdr:col><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:oneCellAnchor>' +
      '<xdr:oneCellAnchor><xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:oneCellAnchor>' +
      '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:absoluteAnchor>' +
      '</xdr:wsDr>',
    'xl/drawings/vmlDrawing1.vml':
      '<xml xmlns:x="urn:schemas-microsoft-com:office:excel">' +
      '<x:ClientData ObjectType="Note"><x:Anchor>1, 15, 3, 2, 3, 15, 7, 4</x:Anchor><x:Row>4</x:Row><x:Column>0</x:Column></x:ClientData>' +
      '<x:ClientData ObjectType="Note"><x:Anchor>1, 15, 0, 2, 3, 15, 3, 4</x:Anchor><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData>' +
      '<x:ClientData ObjectType="Button"><x:Anchor>1, 15, 9, 2, 3, 15, 10, 4</x:Anchor></x:ClientData>' +
      '</xml>',
    'xl/comments1.xml': `<?xml version="1.0"?><comments xmlns="${SPREADSHEET_NS}"><authors><author>a</author></authors><commentList><comment ref="A5" authorId="0"><text><t>x</t></text></comment><comment ref="A1" authorId="0"><text><t>y</t></text></comment></commentList></comments>`,
    'xl/threadedComments/threadedComment1.xml':
      '<?xml version="1.0"?><ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B5" id="{1}"><text>z</text></threadedComment></ThreadedComments>',
    'xl/charts/chart1.xml':
      '<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>Data!$B$2:$B$2</c:f><c:f>Other!A1</c:f><c:f>(Data!$A$1,Data!$A$5)</c:f></c:chartSpace>',
    'xl/charts/_rels/chart1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="${REL_NS}"/>`,
    'xl/pivotCache/pivotCacheDefinition1.xml':
      '<?xml version="1.0"?><pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="data"/></cacheSource></pivotCacheDefinition>',
    'xl/pivotCache/pivotCacheDefinition2.xml':
      '<?xml version="1.0"?><pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="Other"/><worksheetSource name="T"/></cacheSource></pivotCacheDefinition>',
  };

  const workbook = () =>
    book(
      [
        {
          name: 'Data',
          body: `<sheetData><row r="1">${inline('A1', 'Head')}</row><row r="2" s="3" customFormat="1">${inline('A2', 'item', '1')}<c r="B2" s="2"><v>5</v></c></row><row r="5"><c r="A5"><f>SUM(B2:B2)</f><v>5</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" r:id="rId6"/></hyperlinks>`,
        },
        {
          name: "Bob's",
          body: `<sheetData><row r="1"><c r="A1"><f>'Data'!A5+Data!B2</f></c></row></sheetData><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1&gt;Data!$A$5</formula></cfRule></conditionalFormatting><hyperlinks><hyperlink ref="A1" location="'Data'!A5"/></hyperlinks>`,
        },
        { name: 'Other', body: '<sheetData/>' },
      ],
      OTHER_PARTS,
      `<definedNames><definedName name="Area">Data!$A$2:$B$2</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">'Data'!$A$1:$F$9</definedName><definedName name="Elsewhere">Other!$A$1</definedName></definedNames>`
    );

  const patched = () =>
    patchWorkbook(workbook(), [
      { sheet: 'Data', cell: 'B2', value: 6 },
      { sheet: 'Data', duplicateRow: 2, count: 2 },
      { sheet: 'Data', cell: 'B4', value: 7 },
    ]);

  it('applies edits in order around the copied rows', () => {
    expect(sheetData(patched())).toBe(
      `<sheetData><row r="1">${inline('A1', 'Head')}</row>` +
        `<row r="2" s="3" customFormat="1">${inline('A2', 'item', '1')}<c r="B2" s="2"><v>6</v></c></row>` +
        `<row r="3" s="3" customFormat="1">${inline('A3', 'item', '1')}<c r="B3" s="2"><v>6</v></c></row>` +
        `<row r="4" s="3" customFormat="1">${inline('A4', 'item', '1')}<c r="B4" s="2"><v>7</v></c></row>` +
        '<row r="7"><c r="A7"><f>SUM(B2:B4)</f><v>5</v></c></row></sheetData>'
    );
    const sheet = parseExcel(patched()).sheets[0];
    expect(cellAt(sheet, 'B4')?.value).toBe(7);
    expectWellFormed(patched());
  });

  it('shifts formulas, rules and links of sheets with quoted names', () => {
    const xml = text(patched(), 'xl/worksheets/sheet2.xml');
    expect(xml).toContain("<f>'Data'!A7+Data!B2</f>");
    expect(xml).toContain('<formula>A1&gt;Data!$A$7</formula>');
    expect(xml).toContain(`<hyperlink ref="A1" location="'Data'!A7"/>`);
  });

  it('updates names, tables, drawings, notes, charts and pivot caches', () => {
    const output = patched();
    const workbookXml = text(output, 'xl/workbook.xml');
    expect(workbookXml).toContain('<definedName name="Area">Data!$A$2:$B$4</definedName>');
    expect(workbookXml).toContain(">'Data'!$A$1:$F$11</definedName>");
    expect(workbookXml).toContain('<definedName name="Elsewhere">Other!$A$1</definedName>');
    expect(text(output, 'xl/tables/table1.xml')).toContain('ref="A1:B4"><autoFilter ref="A1:B4"/>');
    expect(text(output, 'xl/tables/table1.xml')).toContain(
      '<calculatedColumnFormula>A2*2+$A$7</calculatedColumnFormula>'
    );
    expect(text(output, 'xl/drawings/drawing1.xml').match(/<xdr:row>\d+<\/xdr:row>/g)).toEqual(
      [[0, 5], [0, 2], [0, 4], [5, 6], [5, 8], [0, 6], [6]]
        .flat()
        .map(row => `<xdr:row>${row}</xdr:row>`)
    );
    const vml = text(output, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).toContain('<x:Anchor>1, 15, 5, 2, 3, 15, 9, 4</x:Anchor><x:Row>6</x:Row>');
    expect(vml).toContain('<x:Anchor>1, 15, 0, 2, 3, 15, 3, 4</x:Anchor><x:Row>0</x:Row>');
    expect(vml).toContain('<x:Anchor>1, 15, 9, 2, 3, 15, 10, 4</x:Anchor>');
    expect(text(output, 'xl/comments1.xml')).toContain('<comment ref="A7" authorId="0">');
    expect(text(output, 'xl/comments1.xml')).toContain('<comment ref="A1" authorId="0">');
    expect(text(output, 'xl/threadedComments/threadedComment1.xml')).toContain(
      '<threadedComment ref="B7" id="{1}">'
    );
    expect(text(output, 'xl/charts/chart1.xml')).toContain(
      '<c:f>Data!$B$2:$B$4</c:f><c:f>Other!A1</c:f><c:f>(Data!$A$1,Data!$A$7)</c:f>'
    );
    expect(text(output, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain(
      '<worksheetSource ref="A1:B4" sheet="data"/>'
    );
    expect(text(output, 'xl/pivotCache/pivotCacheDefinition2.xml')).toContain(
      '<worksheetSource ref="A1:B2" sheet="Other"/><worksheetSource name="T"/>'
    );
  });

  it('drops the calculation chain and asks Excel to recalculate', () => {
    const output = patched();
    const entries = unzipSync(output);
    expect(entries['xl/calcChain.xml']).toBeUndefined();
    expect(text(output, '[Content_Types].xml')).not.toContain('calcChain');
    expect(text(output, 'xl/_rels/workbook.xml.rels')).not.toContain('calcChain');
    expect(text(output, 'xl/workbook.xml')).toContain('<calcPr fullCalcOnLoad="1"/>');
  });

  it('copies a self-closing row and a row that is not in the file', () => {
    const template = buildXlsx(
      '<sheetData><row r="1" ht="30" customHeight="1"/><row r="3"><c r="A3"><v>1</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>'
    );
    const output = patchWorkbook(template, [
      { sheet: 'S', duplicateRow: 1 },
      { sheet: 'S', duplicateRow: 3 },
    ]);
    expect(sheetData(output)).toBe(
      '<sheetData><row r="1" ht="30" customHeight="1"/><row r="2" ht="30" customHeight="1"/><row r="5"><c r="A5"><v>1</v></c></row></sheetData>'
    );
    expect(text(output, 'xl/worksheets/sheet1.xml')).toContain(
      '<mergeCells count="2"><mergeCell ref="A3:B3"/><mergeCell ref="A4:B4"/></mergeCells>'
    );
  });

  it('keeps markup it cannot read as it is', () => {
    const template = buildXlsx(
      '<sheetData><row r="1"><c r="A1"><f t="shared" si="7"/><v>1</v></c><c r="B1"><f>"&#60;"&amp;A2&amp;"&#x3E;"</f></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>' +
        '<mergeCells count="2"><mergeCell/><mergeCell ref="bogus"/></mergeCells>' +
        '<dataValidations count="1"><dataValidation type="whole"><formula1>A2</formula1></dataValidation></dataValidations>' +
        '<rowBreaks count="2"><brk id="x"/><brk max="5"/></rowBreaks><drawing r:id="rId2"/>',
      {
        'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
          `<?xml version="1.0"?><Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/missing.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="${OFFICE_REL_NS}/printerSettings" Target="../printerSettings/printerSettings1.bin"/><Relationship Id="rId4" Type="${OFFICE_REL_NS}/image"/></Relationships>`
        ),
        'xl/drawings/drawing1.xml': strToU8(
          '<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:to></xdr:twoCellAnchor><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>3</xdr:row></xdr:from></xdr:oneCellAnchor></xdr:wsDr>'
        ),
      }
    );
    const output = patchWorkbook(template, [{ sheet: 'S', duplicateRow: 1 }]);
    const xml = text(output, 'xl/worksheets/sheet1.xml');
    expect(sheetData(output)).toBe(
      '<sheetData><row r="1"><c r="A1"><f t="shared" si="7"/><v>1</v></c><c r="B1"><f>"&lt;"&amp;A3&amp;"&gt;"</f></c></row>' +
        '<row r="2"><c r="A2"><f t="shared" si="7"/><v>1</v></c><c r="B2"><f>"&lt;"&amp;A4&amp;"&gt;"</f></c></row>' +
        '<row r="3"><c r="A3"><v>2</v></c></row></sheetData>'
    );
    expect(xml).toContain(
      '<mergeCells count="2"><mergeCell/><mergeCell ref="bogus"/></mergeCells>'
    );
    expect(xml).toContain('<dataValidation type="whole"><formula1>A3</formula1></dataValidation>');
    expect(xml).toContain('<rowBreaks count="2"><brk id="x"/><brk max="5"/></rowBreaks>');
    expect(text(output, 'xl/drawings/drawing1.xml').match(/<xdr:row>\d+<\/xdr:row>/g)).toEqual([
      '<xdr:row>0</xdr:row>',
      '<xdr:row>1</xdr:row>',
      '<xdr:row>4</xdr:row>',
    ]);
  });

  it('checks the row number, the count and the sheet', () => {
    const template = buildXlsx('<sheetData/>');
    for (const [edit, message] of [
      [{ sheet: 'S', duplicateRow: 0 }, /duplicateRow 0 must be a row number from 1 to 1048575/],
      [{ sheet: 'S', duplicateRow: 1_048_576 }, /duplicateRow 1048576/],
      [{ sheet: 'S', duplicateRow: 1.5 }, /duplicateRow 1.5/],
      [
        { sheet: 'S', duplicateRow: 3, count: 0 },
        /count 0 must be a whole number from 1 to 1048573/,
      ],
      [
        { sheet: 'S', duplicateRow: 1_048_575, count: 2 },
        /count 2 must be a whole number from 1 to 1/,
      ],
      [{ sheet: 'Nope', duplicateRow: 1 }, /No sheet named "Nope"/],
    ] as const) {
      expectCode(() => patchWorkbook(template, [edit]), 'INVALID_INPUT', message);
    }
  });

  it('refuses a sheet part that is missing or not a worksheet', () => {
    const missing = book([{ name: 'Data', body: '<sheetData/>' }]);
    const entries = unzipSync(missing);
    delete entries['xl/worksheets/sheet1.xml'];
    expectCode(
      () => patchWorkbook(zipSync(entries), [{ sheet: 'Data', duplicateRow: 1 }]),
      'INVALID_FILE',
      /Sheet "Data" has no part xl\/worksheets\/sheet1.xml/
    );
    const chartsheet = book([{ name: 'Data', body: '<sheetPr/>' }]);
    expectCode(
      () => patchWorkbook(chartsheet, [{ sheet: 'Data', duplicateRow: 1 }]),
      'INVALID_INPUT',
      /Sheet "Data" is not a worksheet/
    );
  });

  it('skips sheets whose part is missing or has no cells', () => {
    const entries = unzipSync(
      book([
        { name: 'Data', body: `<sheetData><row r="1">${inline('A1', 'x')}</row></sheetData>` },
        { name: 'Gone', body: '<sheetData/>' },
        { name: 'Chart', body: '<sheetPr/><f>Data!A1</f>' },
      ])
    );
    delete entries['xl/worksheets/sheet2.xml'];
    const output = patchWorkbook(zipSync(entries), [{ sheet: 'Data', duplicateRow: 1 }]);
    expect(text(output, 'xl/worksheets/sheet3.xml')).toContain('<f>Data!A1</f>');
  });
});
