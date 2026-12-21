import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import { ExcelBridgeError, parseExcel, patchWorkbook } from '../src';
import type { PatchEdit } from '../src';
import { REL_NS, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';
import { cellAt, fixture } from './helpers/read';

const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X14_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM_NS = 'http://schemas.microsoft.com/office/excel/2006/main';
const ROOT = `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:x14="${X14_NS}" xmlns:xm="${XM_NS}">`;

const text = (bytes: Uint8Array, path: string) => strFromU8(unzipSync(bytes)[path]);

const sheetData = (bytes: Uint8Array, path = 'xl/worksheets/sheet1.xml') =>
  /<sheetData>[\s\S]*<\/sheetData>/.exec(text(bytes, path))?.[0];

const expectWellFormed = (bytes: Uint8Array) => {
  for (const [path, content] of Object.entries(unzipSync(bytes))) {
    if (/\.(xml|rels|vml)$/.test(path)) {
      expect(XMLValidator.validate(strFromU8(content)), path).toBe(true);
    }
  }
};

const expectCode = (action: () => unknown, code: string, message: string | RegExp) => {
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

const book = (
  sheets: Array<{ name: string; body: string }>,
  extra: Record<string, string> = {},
  workbookTail = ''
): Uint8Array =>
  zipSync({
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'
    ),
    '_rels/.rels': strToU8(`<?xml version="1.0"?><Relationships xmlns="${REL_NS}"/>`),
    'xl/workbook.xml': strToU8(
      `<?xml version="1.0"?><workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets>${sheets
        .map(
          ({ name }, index) =>
            `<sheet name="${name}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`
        )
        .join('')}</sheets>${workbookTail}</workbook>`
    ),
    'xl/_rels/workbook.xml.rels': strToU8(
      `<?xml version="1.0"?><Relationships xmlns="${REL_NS}">${sheets
        .map(
          (_, index) =>
            `<Relationship Id="rId${index + 1}" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`
        )
        .join('')}</Relationships>`
    ),
    ...Object.fromEntries(
      sheets.map(({ body }, index) => [
        `xl/worksheets/sheet${index + 1}.xml`,
        strToU8(`<?xml version="1.0"?>${ROOT}${body}</worksheet>`),
      ])
    ),
    ...Object.fromEntries(Object.entries(extra).map(([path, xml]) => [path, strToU8(xml)])),
  });

describe('patchWorkbook row and column edits on an ExcelJS invoice', () => {
  const invoice = () => fixture('exceljs-template.xlsx');
  const sheet2 = (bytes: Uint8Array) => text(bytes, 'xl/worksheets/sheet2.xml');

  it('inserts styled empty rows below the table and moves the rest down', () => {
    const output = patchWorkbook(invoice(), [
      { sheet: 'Invoice', insertRows: 6, count: 2, copyStyle: true },
    ]);
    const xml = sheet2(output);
    expect(xml).toContain(
      '<row r="5" ht="20" customHeight="1" spans="1:6" x14ac:dyDescent="0.25"><c r="A5" t="s"><v>9</v></c><c r="B5" s="2"/><c r="C5" s="3"/><c r="D5" s="4"><f>B5*C5</f></c><c r="E5" t="s"><v>10</v></c><c r="F5"/></row>' +
        '<row r="6" ht="20" customHeight="1" spans="1:6" x14ac:dyDescent="0.25"><c r="B6" s="2"/><c r="C6" s="3"/><c r="D6" s="4"/></row>' +
        '<row r="7" ht="20" customHeight="1" spans="1:6" x14ac:dyDescent="0.25"><c r="B7" s="2"/><c r="C7" s="3"/><c r="D7" s="4"/></row>' +
        '<row r="9" spans="1:4" x14ac:dyDescent="0.25"><c r="A9" s="5" t="s"><v>8</v></c><c r="D9" s="4"><f>SUM(D5:D5)</f></c></row>'
    );
    expect(xml).toContain('<dimension ref="A1:F14"/>');
    expect(xml).toContain('<mergeCell ref="A13:C13"/>');
    expect(xml).toContain(`<hyperlink ref="A14" r:id="rId1" location="#'Invoice'!D9"/>`);
    expect(text(output, 'xl/tables/table1.xml')).toContain('ref="A4:D5"');
    expect(text(output, 'xl/workbook.xml')).toContain(
      '<definedName name="InvoiceTotal">Invoice!$D$9</definedName>'
    );
    expect(text(output, 'xl/workbook.xml')).toContain(">'Invoice'!$A1:$G18</definedName>");
    expect(text(output, 'xl/worksheets/sheet3.xml')).toContain('<f>Invoice!D9</f>');
    expect(text(output, 'xl/comments2.xml')).toContain('<comment ref="D9" authorId="0">');
    expect(text(output, 'xl/drawings/vmlDrawing2.vml')).toContain(
      '<x:Anchor>4, 6, 7, 14, 6, 2, 11, 16</x:Anchor>'
    );
    expectWellFormed(output);
  });

  it('grows the table when rows go into its body', () => {
    const output = patchWorkbook(invoice(), [{ sheet: 'Invoice', insertRows: 5 }]);
    expect(text(output, 'xl/tables/table1.xml')).toContain(
      'ref="A4:D6" totalsRowShown="1" headerRowCount="1"><autoFilter ref="A4:D6">'
    );
    expect(sheet2(output)).toContain('<c r="D8" s="4"><f>SUM(D6:D6)</f></c>');
  });

  it('deletes a row and turns references to it into #REF!', () => {
    const output = patchWorkbook(invoice(), [{ sheet: 'Invoice', deleteRows: 8 }]);
    const xml = sheet2(output);
    expect(xml).toContain(
      '<row r="8" spans="1:4" x14ac:dyDescent="0.25"><c r="A8" t="s"><v>12</v></c><c r="D8"><f>D7+#REF!</f></c></row>'
    );
    expect(xml).toContain('<dimension ref="A1:F11"/>');
    expect(xml).toContain('<mergeCell ref="A10:C10"/>');
    expect(text(output, 'xl/comments2.xml')).toContain('<comment ref="D7" authorId="0">');
    expect(parseExcel(output).sheets[1].data[7][3]).toMatchObject({ formula: 'D7+#REF!' });
    expectWellFormed(output);
  });

  it('inserts columns after the table and moves cells, widths, rules and the image', () => {
    const output = patchWorkbook(invoice(), [{ sheet: 'Invoice', insertColumns: 'E', count: 2 }]);
    const xml = sheet2(output);
    expect(xml).toContain(
      '<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="8" customWidth="1"/><col min="3" max="8" width="12" customWidth="1"/></cols>'
    );
    expect(xml).toContain('<c r="G5" t="s"><v>10</v></c><c r="H5"/></row>');
    expect(xml).not.toContain('spans=');
    expect(xml).toContain('<mergeCell ref="G5:H5"/>');
    expect(xml).toContain('<dataValidation type="list" allowBlank="1" sqref="G5">');
    expect(xml).toContain('<dimension ref="A1:H12"/>');
    expect(text(output, 'xl/drawings/drawing1.xml')).toContain(
      '<xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row>'
    );
    expect(text(output, 'xl/workbook.xml')).toContain(">'Invoice'!$A1:$I16</definedName>");
    expect(cellAt(parseExcel(output).sheets[1], 'G5')?.value).toBe('per line');
    expectWellFormed(output);
  });

  it('deletes a column, its merge and its width', () => {
    const output = patchWorkbook(invoice(), [{ sheet: 'Invoice', deleteColumns: 'F' }]);
    const xml = sheet2(output);
    expect(xml).toContain('<col min="3" max="5" width="12" customWidth="1"/>');
    expect(xml).toContain(
      '<mergeCells count="2"><mergeCell ref="A1:D1"/><mergeCell ref="A11:C11"/></mergeCells>'
    );
    expect(xml).toContain('<c r="E5" t="s"><v>10</v></c></row>');
    expectWellFormed(output);
  });

  it.each([
    [{ sheet: 'Invoice', insertColumns: 'B' }, 'cuts through the columns of table Lines'],
    [{ sheet: 'Invoice', deleteColumns: 'D' }, 'cuts through the columns of table Lines'],
    [{ sheet: 'Invoice', deleteRows: 4 }, 'cuts through the header or totals row of table Lines'],
    [{ sheet: 'Invoice', deleteRows: 5 }, 'cuts through the header or totals row of table Lines'],
    [
      { sheet: 'Invoice', deleteRows: 4, count: 2 },
      'This edit deletes table Lines. Remove the table from the template first',
    ],
    [{ sheet: 'Invoice', deleteColumns: 'A', count: 4 }, 'This edit deletes table Lines'],
  ])('refuses %j', (edit, message) => {
    expectCode(() => patchWorkbook(invoice(), [edit as PatchEdit]), 'INVALID_INPUT', message);
  });
});

describe('patchWorkbook row and column edits on a hucre chart', () => {
  const chart = () => fixture('hucre-chart-template.xlsx');
  const markers = (bytes: Uint8Array) =>
    text(bytes, 'xl/drawings/drawing1.xml')
      .match(/<xdr:(?:row|col)>\d+<\/xdr:(?:row|col)>/g)
      ?.join('');
  const series = (bytes: Uint8Array) =>
    text(bytes, 'xl/charts/chart1.xml')
      .match(/<c:f>[^<]*<\/c:f>/g)
      ?.join('');

  it('inserts rows and a column and moves the chart and its series', () => {
    const output = patchWorkbook(chart(), [
      { sheet: 'Sales', insertRows: 3, count: 3, copyStyle: true },
      { sheet: 'Sales', insertColumns: 'A' },
    ]);
    expect(sheetData(output)).toBe(
      '<sheetData><row r="1"><c r="B1" t="s" s="1"><v>0</v></c><c r="C1" t="s" s="1"><v>1</v></c></row><row r="2"><c r="B2" t="s"><v>2</v></c><c r="C2" s="2"/></row><row r="3"><c r="C3" s="2"/></row><row r="4"><c r="C4" s="2"/></row><row r="5"><c r="C5" s="2"/></row><row r="7"><c r="B7" t="s" s="3"><v>3</v></c><c r="C7"><f>SUM(C2:C2)</f></c></row></sheetData>'
    );
    expect(text(output, 'xl/worksheets/sheet1.xml')).toContain(
      '<cols><col min="2" max="2" width="14" customWidth="true"/><col min="3" max="3" width="12" customWidth="true"/></cols>'
    );
    expect(markers(output)).toBe(
      [1, 8, 7, 23, 4, 0, 9, 3]
        .map((value, index) =>
          index % 2 ? `<xdr:row>${value}</xdr:row>` : `<xdr:col>${value}</xdr:col>`
        )
        .join('')
    );
    expect(series(output)).toBe('<c:f>Sales!B2:B2</c:f><c:f>Sales!C2:C2</c:f>');
    expectWellFormed(output);
  });

  it('deletes the data row and leaves #REF! in the total and the series', () => {
    const output = patchWorkbook(chart(), [{ sheet: 'Sales', deleteRows: 2 }]);
    expect(sheetData(output)).toBe(
      '<sheetData><row r="1"><c r="A1" t="s" s="1"><v>0</v></c><c r="B1" t="s" s="1"><v>1</v></c></row><row r="3"><c r="A3" t="s" s="3"><v>3</v></c><c r="B3"><f>SUM(#REF!)</f></c></row></sheetData>'
    );
    expect(markers(output)).toBe(
      '<xdr:col>0</xdr:col><xdr:row>4</xdr:row><xdr:col>6</xdr:col><xdr:row>19</xdr:row><xdr:col>3</xdr:col><xdr:row>0</xdr:row><xdr:col>8</xdr:col><xdr:row>3</xdr:row>'
    );
    expect(series(output)).toBe('<c:f>Sales!#REF!</c:f><c:f>Sales!#REF!</c:f>');
    expectWellFormed(output);
  });
});

const KITCHEN_SINK =
  '<dimension ref="A1:F8"/><cols><col min="1" max="2" width="9"/><col min="3" max="3" width="20"/><col min="4" max="6" width="11"/></cols><sheetData>' +
  '<row r="1" spans="1:6"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B6" si="0">A1*2</f><v>2</v></c><c r="C1"><f>SUM(A2:A5)</f></c><c r="D1"><f>A3</f></c><c r="E1"><f>$A$4+A6</f></c></row>' +
  '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/></c><c r="C2"><f t="shared" ref="C2:C4" si="1">A2+1</f></c></row>' +
  '<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/></c><c r="C3"><f t="shared" si="1"/></c></row>' +
  '<row r="4"><c r="A4"><v>4</v></c><c r="B4"><f t="shared" si="0"/></c><c r="C4"><f t="shared" si="1"/></c></row>' +
  '<row r="5"><c r="A5"><v>5</v></c><c r="B5"><f t="shared" si="0"/></c></row>' +
  '<row r="6"><c r="A6"><v>6</v></c><c r="B6"><f t="shared" si="0"/></c></row>' +
  '<row><c><v>7</v></c><c><f t="array" ref="B7:B8">A1:A2</f></c></row>' +
  '<row r="8"><c r="B8"/></row>' +
  '</sheetData>' +
  '<protectedRanges><protectedRange name="p" sqref="A3:B4"/></protectedRanges>' +
  '<autoFilter ref="A1:F6"><filterColumn colId="2"><filters><filter val="1"/></filters></filterColumn><filterColumn colId="4"/><sortState ref="A2:F6"><sortCondition ref="C2:C6"/></sortState></autoFilter>' +
  '<mergeCells count="3"><mergeCell ref="D3:E4"/><mergeCell ref="D2:E5"/><mergeCell ref="E7:F7"/></mergeCells>' +
  '<conditionalFormatting sqref="A3:A4"><cfRule type="expression" priority="1"><formula>A3&gt;0</formula></cfRule></conditionalFormatting>' +
  '<conditionalFormatting sqref="A3:A6"><cfRule type="expression" priority="2"><formula>$A3&gt;$A$1</formula></cfRule></conditionalFormatting>' +
  '<dataValidations count="2"><dataValidation type="whole" sqref="C3:C4"><formula1>0</formula1></dataValidation><dataValidation type="custom" sqref="D1:D6"><formula1>D1&lt;$A$5</formula1></dataValidation></dataValidations>' +
  '<hyperlinks><hyperlink ref="A3" location="Data!A1"/><hyperlink ref="A6" location="Data!A4"/></hyperlinks>' +
  '<rowBreaks count="2" manualBreakCount="2"><brk id="2" max="16383" man="1"/><brk id="5" max="16383" man="1"/></rowBreaks>' +
  '<colBreaks count="2" manualBreakCount="1"><brk id="2" max="1048575" man="1"/><brk id="4" max="1048575"/></colBreaks>' +
  '<ignoredErrors><ignoredError sqref="A3:A4" numberStoredAsText="1"/></ignoredErrors>' +
  '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{1}"/><xm:sqref>A3:A4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>' +
  '<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="2"><x14:dataValidation type="list"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B3</xm:sqref></x14:dataValidation><x14:dataValidation type="list"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B6</xm:sqref></x14:dataValidation></x14:dataValidations></ext>' +
  '<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF376092"/><x14:sparklines><x14:sparkline><xm:f>Data!A1:B1</xm:f><xm:sqref>F3</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>';

const kitchenSink = () =>
  book(
    [
      { name: 'Data', body: KITCHEN_SINK },
      {
        name: 'Other',
        body: '<sheetData><row r="1"><c r="A1"><f>Data!A3+Data!A6+SUM(Data!A1:A8)+Data!F1</f></c></row></sheetData>',
      },
      { name: 'Lists', body: '<sheetData/>' },
    ],
    {},
    '<definedNames><definedName name="Gone">Data!$A$3:$B$4</definedName><definedName name="Kept">Data!$A$1:$A$6</definedName></definedNames>'
  );

describe('deleting rows in the raw sheet XML', () => {
  const output = () => patchWorkbook(kitchenSink(), [{ sheet: 'Data', deleteRows: 3, count: 2 }]);

  it('removes the rows and renumbers or breaks the formulas', () => {
    expect(sheetData(output())).toBe(
      '<sheetData>' +
        '<row r="1" spans="1:6"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B4" si="0">A1*2</f><v>2</v></c><c r="C1"><f>SUM(A2:A3)</f></c><c r="D1"><f>#REF!</f></c><c r="E1"><f>#REF!+A4</f></c></row>' +
        '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/></c><c r="C2"><f t="shared" ref="C2" si="1">A2+1</f></c></row>' +
        '<row r="3"><c r="A3"><v>5</v></c><c r="B3"><f t="shared" si="0"/></c></row>' +
        '<row r="4"><c r="A4"><v>6</v></c><c r="B4"><f t="shared" si="0"/></c></row>' +
        '<row r="5"><c><v>7</v></c><c><f t="array" ref="B5:B6">A1:A2</f></c></row>' +
        '<row r="6"><c r="B6"/></row>' +
        '</sheetData>'
    );
  });

  it('drops what lived in the rows and shrinks or moves the rest', () => {
    const xml = text(output(), 'xl/worksheets/sheet1.xml');
    const tail = xml.slice(xml.indexOf('</sheetData>') + '</sheetData>'.length);
    expect(tail).toBe(
      '<autoFilter ref="A1:F4"><filterColumn colId="2"><filters><filter val="1"/></filters></filterColumn><filterColumn colId="4"/><sortState ref="A2:F4"><sortCondition ref="C2:C4"/></sortState></autoFilter>' +
        '<mergeCells count="2"><mergeCell ref="D2:E3"/><mergeCell ref="E5:F5"/></mergeCells>' +
        '<conditionalFormatting sqref="A3:A4"><cfRule type="expression" priority="2"><formula>$A3&gt;$A$1</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="1"><dataValidation type="custom" sqref="D1:D4"><formula1>D1&lt;$A$3</formula1></dataValidation></dataValidations>' +
        '<hyperlinks><hyperlink ref="A4" location="Data!#REF!"/></hyperlinks>' +
        '<rowBreaks count="1" manualBreakCount="1"><brk id="3" max="16383" man="1"/></rowBreaks>' +
        '<colBreaks count="2" manualBreakCount="1"><brk id="2" max="1048575" man="1"/><brk id="4" max="1048575"/></colBreaks>' +
        '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B4</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>'
    );
    expect(xml).toContain('<dimension ref="A1:F6"/>');
    expectWellFormed(output());
  });

  it('updates other sheets and names', () => {
    expect(text(output(), 'xl/worksheets/sheet2.xml')).toContain(
      '<f>Data!#REF!+Data!A4+SUM(Data!A1:A6)+Data!F1</f>'
    );
    const workbook = text(output(), 'xl/workbook.xml');
    expect(workbook).toContain('<definedName name="Gone">Data!#REF!</definedName>');
    expect(workbook).toContain('<definedName name="Kept">Data!$A$1:$A$4</definedName>');
  });

  it('removes every rule, link and break when their rows go', () => {
    const output = patchWorkbook(
      buildXlsx(
        '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells><dataValidations count="1"><dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" location="S!A2"/></hyperlinks><rowBreaks count="1" manualBreakCount="1"><brk id="0" man="1"/></rowBreaks><autoFilter ref="A1:B1"/><extLst><ext uri="{X}"><x14:sparklineGroups xmlns:x14="x" xmlns:xm="m"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>S!B1</xm:f><xm:sqref>A1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>'
      ),
      [{ sheet: 'S', deleteRows: 1 }]
    );
    expect(text(output, 'xl/worksheets/sheet1.xml')).toBe(
      `<?xml version="1.0"?><worksheet xmlns="${SPREADSHEET_NS}"><sheetData></sheetData></worksheet>`
    );
  });
});

describe('column edits in the raw sheet XML', () => {
  it('deletes a column', () => {
    const output = patchWorkbook(kitchenSink(), [{ sheet: 'Data', deleteColumns: 'C' }]);
    const xml = text(output, 'xl/worksheets/sheet1.xml');
    expect(xml).toContain(
      '<dimension ref="A1:E8"/><cols><col min="1" max="2" width="9"/><col min="3" max="5" width="11"/></cols>'
    );
    expect(sheetData(output)).toContain(
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B6" si="0">A1*2</f><v>2</v></c><c r="C1"><f>A3</f></c><c r="D1"><f>$A$4+A6</f></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/></c></row>'
    );
    expect(sheetData(output)).toContain(
      '<row><c><v>7</v></c><c><f t="array" ref="B7:B8">A1:A2</f></c></row>'
    );
    for (const expected of [
      '<autoFilter ref="A1:E6"><filterColumn colId="3"/></autoFilter>',
      '<mergeCells count="3"><mergeCell ref="C3:D4"/><mergeCell ref="C2:D5"/><mergeCell ref="D7:E7"/></mergeCells>',
      '<dataValidations count="1"><dataValidation type="custom" sqref="C1:C6"><formula1>C1&lt;$A$5</formula1></dataValidation></dataValidations>',
      '<rowBreaks count="2" manualBreakCount="2"><brk id="2" max="16383" man="1"/><brk id="5" max="16383" man="1"/></rowBreaks>',
      '<colBreaks count="1" manualBreakCount="0"><brk id="3" max="1048575"/></colBreaks>',
      '<xm:sqref>E3</xm:sqref>',
    ]) {
      expect(xml).toContain(expected);
    }
    expect(text(output, 'xl/worksheets/sheet2.xml')).toContain(
      '<f>Data!A3+Data!A6+SUM(Data!A1:A8)+Data!E1</f>'
    );
    expectWellFormed(output);
  });

  it('inserts columns and gives moved cells a reference', () => {
    const output = patchWorkbook(kitchenSink(), [{ sheet: 'Data', insertColumns: 'b', count: 2 }]);
    const xml = text(output, 'xl/worksheets/sheet1.xml');
    for (const expected of [
      '<dimension ref="A1:H8"/><cols><col min="1" max="4" width="9"/><col min="5" max="5" width="20"/><col min="6" max="8" width="11"/></cols>',
      '<row><c><v>7</v></c><c r="D7"><f t="array" ref="D7:D8">A1:A2</f></c></row>',
      '<c r="E2"><f t="shared" ref="E2:E4" si="1">A2+1</f></c>',
      '<protectedRange name="p" sqref="A3:D4"/>',
      '<autoFilter ref="A1:H6"><filterColumn colId="4"><filters><filter val="1"/></filters></filterColumn><filterColumn colId="6"/><sortState ref="A2:H6"><sortCondition ref="E2:E6"/></sortState></autoFilter>',
      '<colBreaks count="2" manualBreakCount="1"><brk id="4" max="1048575" man="1"/><brk id="6" max="1048575"/></colBreaks>',
      '<xm:f>Data!A1:D1</xm:f><xm:sqref>H3</xm:sqref>',
      '<xm:sqref>D3</xm:sqref>',
    ]) {
      expect(xml).toContain(expected);
    }
    expectWellFormed(output);
  });

  it('keeps col entries it cannot read and drops an emptied list', () => {
    const output = patchWorkbook(
      buildXlsx(
        '<cols><col min="2" max="2" width="5"/><col width="3"/><col min="4" max="3"/></cols><sheetData/>'
      ),
      [{ sheet: 'S', deleteColumns: 'B' }]
    );
    expect(text(output, 'xl/worksheets/sheet1.xml')).toContain(
      '<cols><col width="3"/><col min="4" max="3"/></cols>'
    );
    const emptied = patchWorkbook(
      buildXlsx('<cols><col min="2" max="2" width="5"></col></cols><sheetData/>'),
      [{ sheet: 'S', deleteColumns: 'B' }]
    );
    expect(text(emptied, 'xl/worksheets/sheet1.xml')).toContain('<sheetData/>');
    expect(text(emptied, 'xl/worksheets/sheet1.xml')).not.toContain('<cols');
  });
});

const OTHER = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const marker = (col: number, row: number, offset = 0) =>
  `<xdr:col>${col}</xdr:col><xdr:colOff>${offset}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${offset}</xdr:rowOff>`;
const twoCell = (from: string, to: string, editAs = '') =>
  `<xdr:twoCellAnchor${editAs ? ` editAs="${editAs}"` : ''}><xdr:from>${from}</xdr:from><xdr:to>${to}</xdr:to><xdr:clientData/></xdr:twoCellAnchor>`;

const ATTACHED = {
  'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0"?><Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="${OFFICE_REL_NS}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId4" Type="${OFFICE_REL_NS}/comments" Target="../comments1.xml"/><Relationship Id="rId5" Type="${OTHER}" Target="../threadedComments/threadedComment1.xml"/></Relationships>`,
  'xl/tables/table1.xml': `<?xml version="1.0"?><table xmlns="${SPREADSHEET_NS}" id="1" name="T" displayName="T" ref="C10:D13" totalsRowCount="1"><autoFilter ref="C10:D12"/><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B" totalsRowFunction="custom"><calculatedColumnFormula>T[[#This Row],[A]]*$A$5</calculatedColumnFormula><totalsRowFormula>SUM(T[B])+$A$9</totalsRowFormula></tableColumn></tableColumns></table>`,
  'xl/drawings/drawing1.xml':
    `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">` +
    twoCell(marker(0, 0), marker(1, 3)) +
    twoCell(marker(1, 1), marker(2, 2)) +
    twoCell(marker(1, 1), marker(2, 2), 'absolute') +
    twoCell(marker(0, 3), marker(1, 6), 'oneCell') +
    twoCell(marker(0, 0), marker(1, 6), 'oneCell') +
    `<xdr:oneCellAnchor><xdr:from>${marker(2, 2)}</xdr:from><xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:oneCellAnchor>` +
    twoCell(marker(2, 2, 50), marker(5, 5, 7)) +
    '</xdr:wsDr>',
  'xl/drawings/vmlDrawing1.vml':
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    '<v:shapetype id="t202"/><v:shape id="s1" type="#t202"><x:ClientData ObjectType="Note"><x:Anchor>3, 15, 0, 2, 5, 15, 4, 4</x:Anchor><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
    '<v:shape id="s2" type="#t202"><x:ClientData ObjectType="Note"><x:Anchor>3, 15, 4, 2, 5, 15, 8, 4</x:Anchor><x:Row>5</x:Row><x:Column>3</x:Column></x:ClientData></v:shape>' +
    '<v:shape id="s3"><x:ClientData ObjectType="Button"><x:Anchor>1, 15, 1, 2, 3, 15, 2, 4</x:Anchor></x:ClientData></v:shape><v:shape id="s4"><v:textbox/></v:shape></xml>',
  'xl/comments1.xml': `<?xml version="1.0"?><comments xmlns="${SPREADSHEET_NS}"><authors><author>a</author></authors><commentList><comment ref="B2" authorId="0"><text><t>gone</t></text></comment><comment ref="D6" authorId="0"><text><t>moves</t></text></comment><comment ref="A1" authorId="0"><text><t>stays</t></text></comment></commentList></comments>`,
  'xl/threadedComments/threadedComment1.xml':
    '<?xml version="1.0"?><ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B2" id="{1}"><text>gone</text></threadedComment><threadedComment ref="B2" id="{2}" parentId="{1}"><text>reply</text></threadedComment><threadedComment ref="D6" id="{3}"><text>moves</text></threadedComment></ThreadedComments>',
  'xl/charts/chart1.xml':
    '<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>Data!$B$2:$B$5</c:f><c:f>Data!$B$2</c:f><c:f>Data!$D$2:$D$9</c:f></c:chartSpace>',
  'xl/pivotCache/pivotCacheDefinition1.xml':
    '<?xml version="1.0"?><pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:D9" sheet="Data"/></cacheSource></pivotCacheDefinition>',
};

const attached = () =>
  book(
    [
      {
        name: 'Data',
        body: '<sheetData/><drawing r:id="rId2"/><legacyDrawing r:id="rId3"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
      },
    ],
    ATTACHED
  );

describe('edits and the parts of a sheet', () => {
  const rowsOf = (bytes: Uint8Array) =>
    text(bytes, 'xl/drawings/drawing1.xml')
      .match(/<xdr:(?:row|rowOff)>\d+<\/xdr:(?:row|rowOff)>/g)
      ?.map(tag => Number(/\d+/.exec(tag)?.[0]));
  const colsOf = (bytes: Uint8Array) =>
    text(bytes, 'xl/drawings/drawing1.xml')
      .match(/<xdr:(?:col|colOff)>\d+<\/xdr:(?:col|colOff)>/g)
      ?.map(tag => Number(/\d+/.exec(tag)?.[0]));

  it('deletes rows from tables, drawings, notes, charts and pivot caches', () => {
    const output = patchWorkbook(attached(), [{ sheet: 'Data', deleteRows: 2, count: 2 }]);
    expect(text(output, 'xl/tables/table1.xml')).toContain(
      'ref="C8:D11" totalsRowCount="1"><autoFilter ref="C8:D10"/>'
    );
    expect(text(output, 'xl/tables/table1.xml')).toContain(
      '<calculatedColumnFormula>T[[#This Row],[A]]*$A$3</calculatedColumnFormula><totalsRowFormula>SUM(T[B])+$A$7</totalsRowFormula>'
    );
    expect(rowsOf(output)).toEqual([
      0, 0, 1, 0, 1, 0, 1, 0, 1, 0, 2, 0, 1, 0, 4, 0, 0, 0, 6, 0, 1, 0, 1, 0, 3, 7,
    ]);
    const vml = text(output, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).not.toContain('id="s1"');
    expect(vml).toContain('<x:Anchor>3, 15, 2, 2, 5, 15, 6, 4</x:Anchor><x:Row>3</x:Row>');
    expect(vml).toContain('<x:Anchor>1, 15, 1, 2, 3, 15, 2, 4</x:Anchor>');
    expect(text(output, 'xl/comments1.xml')).toContain(
      '<commentList><comment ref="D4" authorId="0"><text><t>moves</t></text></comment><comment ref="A1" authorId="0">'
    );
    expect(text(output, 'xl/threadedComments/threadedComment1.xml')).toContain(
      '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="D4" id="{3}">'
    );
    expect(text(output, 'xl/charts/chart1.xml')).toContain(
      '<c:f>Data!$B$2:$B$3</c:f><c:f>Data!#REF!</c:f><c:f>Data!$D$2:$D$7</c:f>'
    );
    expect(text(output, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain(
      '<worksheetSource ref="A1:D7" sheet="Data"/>'
    );
    expectWellFormed(output);
  });

  it('inserts a column in every part', () => {
    const output = patchWorkbook(attached(), [{ sheet: 'Data', insertColumns: 'A' }]);
    expect(text(output, 'xl/tables/table1.xml')).toContain('ref="D10:E13"');
    expect(text(output, 'xl/tables/table1.xml')).toContain('$B$5</calculatedColumnFormula>');
    expect(colsOf(output)).toEqual([
      1, 0, 2, 0, 2, 0, 3, 0, 1, 0, 2, 0, 1, 0, 2, 0, 1, 0, 2, 0, 3, 0, 3, 50, 6, 7,
    ]);
    const vml = text(output, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).toContain(
      '<x:Anchor>4, 15, 0, 2, 6, 15, 4, 4</x:Anchor><x:Row>1</x:Row><x:Column>2</x:Column>'
    );
    expect(vml).toContain('<x:Anchor>1, 15, 1, 2, 3, 15, 2, 4</x:Anchor>');
    expect(text(output, 'xl/comments1.xml')).toContain('<comment ref="C2" authorId="0">');
    expect(text(output, 'xl/charts/chart1.xml')).toContain('<c:f>Data!$C$2:$C$5</c:f>');
    expect(text(output, 'xl/pivotCache/pivotCacheDefinition1.xml')).toContain('ref="B1:E9"');
  });

  it('deletes a column with notes and drawings', () => {
    const output = patchWorkbook(attached(), [{ sheet: 'Data', deleteColumns: 'B' }]);
    expect(colsOf(output)).toEqual([
      0, 0, 1, 0, 1, 0, 1, 0, 1, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 1, 0, 1, 50, 4, 7,
    ]);
    const vml = text(output, 'xl/drawings/vmlDrawing1.vml');
    expect(vml).not.toContain('id="s1"');
    expect(vml).toContain(
      '<x:Anchor>2, 15, 4, 2, 4, 15, 8, 4</x:Anchor><x:Row>5</x:Row><x:Column>2</x:Column>'
    );
    expect(text(output, 'xl/comments1.xml')).not.toContain('gone');
    expect(text(output, 'xl/tables/table1.xml')).toContain('ref="B10:C13"');
  });

  it('inserts rows above the table and grows its formulas range', () => {
    const output = patchWorkbook(attached(), [{ sheet: 'Data', insertRows: 13 }]);
    expect(text(output, 'xl/tables/table1.xml')).toContain(
      'ref="C10:D14" totalsRowCount="1"><autoFilter ref="C10:D13"/>'
    );
  });
});

describe('formulas the edits cannot keep', () => {
  const arrays = () =>
    buildXlsx(
      '<sheetData><row r="2"><c r="B2"><f t="array" ref="B2:B4">A2:A4*2</f></c><c r="C2"><f t="array" ref="C2:D2">A2:B2</f></c></row></sheetData>'
    );

  it.each([
    [
      { sheet: 'S', insertRows: 3 },
      'Cell S!B2 holds an array formula or data table over B2:B4, which this edit would split',
    ],
    [{ sheet: 'S', deleteRows: 4 }, 'over B2:B4'],
    [
      { sheet: 'S', deleteColumns: 'D' },
      'Cell S!C2 holds an array formula or data table over C2:D2',
    ],
    [{ sheet: 'S', insertColumns: 'D' }, 'over C2:D2'],
  ])('refuses to split an array formula with %j', (edit, message) => {
    expectCode(() => patchWorkbook(arrays(), [edit as PatchEdit]), 'UNSUPPORTED', message);
  });

  it('moves array formulas it does not split', () => {
    expect(sheetData(patchWorkbook(arrays(), [{ sheet: 'S', insertRows: 2 }]))).toBe(
      '<sheetData><row r="3"><c r="B3"><f t="array" ref="B3:B5">A3:A5*2</f></c><c r="C3"><f t="array" ref="C3:D3">A3:B3</f></c></row></sheetData>'
    );
    expect(sheetData(patchWorkbook(arrays(), [{ sheet: 'S', deleteRows: 1 }]))).toBe(
      '<sheetData><row r="1"><c r="B1"><f t="array" ref="B1:B3">A1:A3*2</f></c><c r="C1"><f t="array" ref="C1:D1">A1:B1</f></c></row></sheetData>'
    );
  });

  it('unshares a group whose first cell is deleted', () => {
    const output = patchWorkbook(
      buildXlsx(
        '<sheetData><row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">B1+1</f></c></row><row r="2"><c r="A2"><f t="shared" si="0"/></c></row><row r="3"><c r="A3"><f t="shared" si="0"/></c></row></sheetData>'
      ),
      [{ sheet: 'S', deleteRows: 1 }]
    );
    expect(sheetData(output)).toBe(
      '<sheetData><row r="1"><c r="A1"><f>B1+1</f></c></row><row r="2"><c r="A2"><f>B2+1</f></c></row></sheetData>'
    );
  });
});

describe('inserting rows with styles', () => {
  it('copies a self-closing styled row and copies nothing above the first row', () => {
    const template = buildXlsx(
      '<sheetData><row r="1" s="4" customFormat="1" hidden="1" collapsed="1" ht="30" customHeight="1"/><row r="2"><c r="A2" s="1"><v>1</v></c></row></sheetData>'
    );
    expect(
      sheetData(patchWorkbook(template, [{ sheet: 'S', insertRows: 2, copyStyle: true }]))
    ).toBe(
      '<sheetData><row r="1" s="4" customFormat="1" hidden="1" collapsed="1" ht="30" customHeight="1"/><row r="2" s="4" customFormat="1" ht="30" customHeight="1"></row><row r="3"><c r="A3" s="1"><v>1</v></c></row></sheetData>'
    );
    expect(
      sheetData(patchWorkbook(template, [{ sheet: 'S', insertRows: 1, copyStyle: true }]))
    ).toBe(
      '<sheetData><row r="2" s="4" customFormat="1" hidden="1" collapsed="1" ht="30" customHeight="1"/><row r="3"><c r="A3" s="1"><v>1</v></c></row></sheetData>'
    );
    expect(sheetData(patchWorkbook(template, [{ sheet: 'S', insertRows: 3 }]))).toBe(
      '<sheetData><row r="1" s="4" customFormat="1" hidden="1" collapsed="1" ht="30" customHeight="1"/><row r="2"><c r="A2" s="1"><v>1</v></c></row></sheetData>'
    );
  });

  it('applies edits in order with cell edits', () => {
    const output = patchWorkbook(
      buildXlsx('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'),
      [
        { sheet: 'S', cell: 'A2', value: 2 },
        { sheet: 'S', insertRows: 2 },
        { sheet: 'S', cell: 'A2', value: 'new' },
        { sheet: 'S', insertColumns: 'A' },
      ]
    );
    const sheet = parseExcel(output).sheets[0];
    expect(cellAt(sheet, 'B1')?.value).toBe(1);
    expect(cellAt(sheet, 'B2')?.value).toBe('new');
    expect(cellAt(sheet, 'B3')?.value).toBe(2);
  });
});

describe('checking line edits', () => {
  const template = () =>
    buildXlsx(
      '<sheetData><row r="1048576"><c r="A1048576"><v>1</v></c></row><row r="1"><c r="XFD1"><v>1</v></c></row></sheetData>'
    );

  it.each([
    [{ sheet: 'S', insertRows: 0 }, 'insertRows 0 must be a row number from 1 to 1048576'],
    [{ sheet: 'S', deleteRows: 1.5 }, 'deleteRows 1.5 must be a row number'],
    [{ sheet: 'S', deleteRows: '2' }, 'deleteRows 2 must be a row number'],
    [{ sheet: 'S', insertRows: 1_048_577 }, 'insertRows 1048577'],
    [{ sheet: 'S', insertColumns: 'A1' }, 'insertColumns "A1" must be a column from A to XFD'],
    [{ sheet: 'S', deleteColumns: 'XFE' }, 'deleteColumns "XFE" must be a column from A to XFD'],
    [{ sheet: 'S', deleteColumns: 3 }, 'deleteColumns "3"'],
    [{ sheet: 'S', deleteRows: 10, count: 0 }, 'count 0 must be a whole number from 1 to 1048567'],
    [{ sheet: 'S', deleteColumns: 'XFD', count: 2 }, 'count 2 must be a whole number from 1 to 1'],
    [{ sheet: 'S', insertRows: 1, count: 1.5 }, 'count 1.5'],
    [{ sheet: 'Nope', insertRows: 1 }, 'No sheet named "Nope"'],
  ])('rejects %j', (edit, message) => {
    expectCode(
      () => patchWorkbook(template(), [edit as unknown as PatchEdit]),
      'INVALID_INPUT',
      message
    );
  });

  it('refuses to push cells off the sheet', () => {
    expectCode(
      () => patchWorkbook(template(), [{ sheet: 'S', insertRows: 5 }]),
      'INVALID_INPUT',
      'Inserting rows at row 5 of "S" would push cells past row 1048576, the last one'
    );
    expectCode(
      () => patchWorkbook(template(), [{ sheet: 'S', insertColumns: 'C', count: 3 }]),
      'INVALID_INPUT',
      'Inserting columns at column C of "S" would push cells past column XFD, the last one'
    );
  });

  it('refuses a sheet part that is missing or not a worksheet', () => {
    const entries = unzipSync(book([{ name: 'Data', body: '<sheetData/>' }]));
    delete entries['xl/worksheets/sheet1.xml'];
    expectCode(
      () => patchWorkbook(zipSync(entries), [{ sheet: 'Data', deleteRows: 1 }]),
      'INVALID_FILE',
      'Sheet "Data" has no part xl/worksheets/sheet1.xml'
    );
    expectCode(
      () =>
        patchWorkbook(book([{ name: 'Data', body: '<sheetPr/>' }]), [
          { sheet: 'Data', insertColumns: 'A' },
        ]),
      'INVALID_INPUT',
      'Sheet "Data" is not a worksheet'
    );
  });

  it('keeps markup it cannot read while deleting', () => {
    const output = patchWorkbook(
      buildXlsx(
        '<sheetData/><mergeCells count="1"><mergeCell ref="bogus"/></mergeCells><autoFilter ref="bad"><filterColumn colId="x"/></autoFilter><hyperlinks><hyperlink location="S!A1"/></hyperlinks><rowBreaks count="1"><brk id="x"/></rowBreaks><dataValidations count="1"><dataValidation type="whole" sqref="?"><formula1>1</formula1></dataValidation></dataValidations>' +
          `<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`,
        {
          'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
            `<?xml version="1.0"?><Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/></Relationships>`
          ),
          'xl/tables/table1.xml': strToU8(`<table xmlns="${SPREADSHEET_NS}" ref="nope"/>`),
        }
      ),
      [{ sheet: 'S', deleteColumns: 'A' }]
    );
    const xml = text(output, 'xl/worksheets/sheet1.xml');
    expect(xml).toContain('<mergeCell ref="bogus"/>');
    expect(xml).toContain('<autoFilter ref="bad"><filterColumn colId="x"/></autoFilter>');
    expect(xml).toContain('<hyperlink location="S!#REF!"/>');
    expect(xml).toContain('<rowBreaks count="1"><brk id="x"/></rowBreaks>');
    expect(xml).toContain('sqref="?"');
  });

  it('moves autofilter columns that keep their colId and drops an emptied sort', () => {
    const output = patchWorkbook(
      buildXlsx(
        '<sheetData/><autoFilter ref="B1:D5"><filterColumn colId="0"/><filterColumn colId="1"/><sortState ref="C2:C5"><sortCondition ref="C2:C5"/></sortState></autoFilter>'
      ),
      [{ sheet: 'S', deleteColumns: 'C' }]
    );
    expect(text(output, 'xl/worksheets/sheet1.xml')).toContain(
      '<autoFilter ref="B1:C5"><filterColumn colId="0"/></autoFilter>'
    );
    const filterGone = patchWorkbook(buildXlsx('<sheetData/><autoFilter ref="B1:B5"/>'), [
      { sheet: 'S', deleteColumns: 'B' },
    ]);
    expect(text(filterGone, 'xl/worksheets/sheet1.xml')).not.toContain('autoFilter');
  });
});
