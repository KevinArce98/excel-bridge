import { describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import {
  ExcelBridgeError,
  createExcelFileBuffer,
  isExcelBridgeError,
  parseOds,
  parseOdsFromFile,
  readNotes,
  readTables,
} from '../src';
import type { ParsedSheet } from '../src';
import {
  LIBREOFFICE_STYLES,
  LIBREOFFICE_TAIL,
  ODS_MIMETYPE,
  buildOds,
  empty,
  float,
  frozenTable,
  metaXml,
  row,
  settingsXml,
  table,
  text,
} from './helpers/ods';

const valuesOf = (sheet: ParsedSheet) =>
  sheet.data.map(cells =>
    cells.map(cell => (cell.value instanceof Date ? cell.value.toISOString() : cell.value))
  );

const sheetOf = (rows: string, automaticStyles = '', columns?: string) =>
  parseOds(buildOds({ automaticStyles, body: table('Sheet1', rows, columns) })).sheets[0];

const failureOf = (run: () => unknown): ExcelBridgeError => {
  try {
    run();
  } catch (error) {
    if (isExcelBridgeError(error)) return error;
    throw error;
  }
  throw new Error('expected an ExcelBridgeError');
};

const local = (...parts: number[]) =>
  new Date(
    parts[0],
    parts[1] - 1,
    parts[2],
    parts[3] ?? 0,
    parts[4] ?? 0,
    parts[5] ?? 0,
    parts[6] ?? 0
  );

describe('parseOds values', () => {
  it('reads every value type a LibreOffice file holds', () => {
    const sheet = sheetOf(
      row(
        float(1.5) +
          `<table:table-cell office:value-type="percentage" office:value="0.25" calcext:value-type="percentage"><text:p>25%</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="currency" office:currency="EUR" office:value="9.99" calcext:value-type="currency"><text:p>9,99 €</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="date" office:date-value="2024-01-15" calcext:value-type="date"><text:p>01/15/24</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="date" office:date-value="2024-02-29T10:30:05.123456789" calcext:value-type="date"><text:p>x</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="time" office:time-value="PT10H30M00S" calcext:value-type="time"><text:p>10:30</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="boolean" office:boolean-value="true" calcext:value-type="boolean"><text:p>TRUE</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="boolean" office:boolean-value="false"><text:p>FALSE</text:p></table:table-cell>` +
          text('hello') +
          `<table:table-cell office:value-type="string" office:string-value="from attribute"><text:p>shown</text:p></table:table-cell>`
      ) + LIBREOFFICE_TAIL
    );
    expect(sheet.data).toHaveLength(1);
    expect(sheet.data[0].map(cell => cell.type)).toEqual([
      'number',
      'number',
      'number',
      'date',
      'date',
      'date',
      'boolean',
      'boolean',
      'string',
      'string',
    ]);
    expect(sheet.data[0].map(cell => cell.value)).toEqual([
      1.5,
      0.25,
      9.99,
      local(2024, 1, 15),
      local(2024, 2, 29, 10, 30, 5, 123),
      local(1899, 12, 30, 10, 30),
      true,
      false,
      'hello',
      'from attribute',
    ]);
    expect(sheet.data[0][9].coordinate).toBe('J1');
  });

  it('reads times past a day, negative durations and malformed values', () => {
    const sheet = sheetOf(
      row(
        `<table:table-cell office:value-type="time" office:time-value="P1DT12H"/>` +
          `<table:table-cell office:value-type="time" office:time-value="-PT6H"/>` +
          `<table:table-cell office:value-type="time" office:time-value="soon"><text:p>soon</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="time" office:time-value="nope"/>` +
          `<table:table-cell office:value-type="date" office:date-value="2024-13-45"><text:p>bad</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="date" office:date-value="never"/>` +
          `<table:table-cell office:value-type="float" office:value="abc"/>` +
          `<table:table-cell office:value-type="float"/>` +
          `<table:table-cell office:value-type="boolean" office:boolean-value="1"/>`
      )
    );
    expect(sheet.data[0].map(cell => [cell.type, cell.value])).toEqual([
      ['date', local(1899, 12, 31, 12)],
      ['number', -0.25],
      ['string', 'soon'],
      ['string', ''],
      ['string', 'bad'],
      ['string', 'never'],
      ['error', '#NUM!'],
      ['error', '#NUM!'],
      ['boolean', true],
    ]);
  });

  it('treats text without a value type as a string and void cells as empty', () => {
    const sheet = sheetOf(
      row(
        `<table:table-cell><text:p>plain</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="void"/>` +
          `<table:table-cell office:value-type="string"/>`
      )
    );
    expect(sheet.data[0].map(cell => [cell.type, cell.value])).toEqual([
      ['string', 'plain'],
      ['empty', null],
      ['string', ''],
    ]);
  });

  it('applies the whitespace rules of OpenDocument text', () => {
    const sheet = sheetOf(
      row(
        `<table:table-cell office:value-type="string"><text:p>  two   spaces\n here  </text:p></table:table-cell>` +
          `<table:table-cell office:value-type="string"><text:p>a<text:s/>b<text:s text:c="3"/>c</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="string"><text:p><text:s/>lead<text:s/></text:p></table:table-cell>` +
          `<table:table-cell office:value-type="string"><text:p>tab<text:tab/>here<text:line-break/>next</text:p></table:table-cell>` +
          `<table:table-cell office:value-type="string"><text:p>one</text:p><text:p>two</text:p><text:h>three</text:h></table:table-cell>` +
          `<table:table-cell office:value-type="string"><text:p>Mixed <text:span text:style-name="T1">bold</text:span> and <text:a xlink:href="https://example.com">a link</text:a></text:p></table:table-cell>` +
          `<table:table-cell office:value-type="string"><text:p>x <text:s text:c="0"/>y <text:s text:c="nope"/>z</text:p></table:table-cell>`
      )
    );
    expect(sheet.data[0].map(cell => cell.value)).toEqual([
      'two spaces here',
      'a b   c',
      ' lead ',
      'tab\there\nnext',
      'one\ntwo\nthree',
      'Mixed bold and a link',
      'x  y  z',
    ]);
  });

  it('decodes entities and character references', () => {
    const sheet = sheetOf(row(text('&lt;a&gt; &amp; &#233;&#x4E2D;')));
    expect(sheet.data[0][0].value).toBe('<a> & é中');
  });

  it('reads formulas in OpenFormula syntax with their cached values', () => {
    const sheet = sheetOf(
      row(float(2) + float(3)) +
        row(
          `<table:table-cell table:formula="of:=SUM([.A1:.B1])" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell>` +
            `<table:table-cell table:formula="of:=IF([.A1]&gt;1;&quot;big&quot;;&quot;small&quot;)" office:value-type="string" office:string-value="big"><text:p>big</text:p></table:table-cell>` +
            `<table:table-cell table:formula="of:=[$Other.A1]*2" office:value-type="float" office:value="8"/>` +
            `<table:table-cell table:formula="of:=1/0" office:value-type="float" office:value="0" calcext:value-type="error"><text:p>#DIV/0!</text:p></table:table-cell>` +
            `<table:table-cell table:formula="of:=TRUE()" office:value-type="boolean" office:boolean-value="true"/>` +
            `<table:table-cell table:formula="of:=NOW()"/>` +
            `<table:table-cell table:formula="of:=[.A1]+" calcext:value-type="error"><text:p>Err:502</text:p></table:table-cell>` +
            `<table:table-cell table:formula="of:=#N/A" calcext:value-type="error"><text:p>#N/A</text:p></table:table-cell>` +
            `<table:table-cell table:formula="of:=X" calcext:value-type="error"><text:p>not an error</text:p></table:table-cell>`
        )
    );
    expect(sheet.data[1].map(({ type, value, formula }) => ({ type, value, formula }))).toEqual([
      { type: 'number', value: 5, formula: 'SUM(A1:B1)' },
      { type: 'string', value: 'big', formula: 'IF(A1>1,"big","small")' },
      { type: 'number', value: 8, formula: 'Other!A1*2' },
      { type: 'error', value: '#DIV/0!', formula: '1/0' },
      { type: 'boolean', value: true, formula: 'TRUE' },
      { type: 'empty', value: null, formula: 'NOW()' },
      { type: 'error', value: 'Err:502', formula: 'A1+' },
      { type: 'error', value: '#N/A', formula: undefined },
      { type: 'error', value: '#VALUE!', formula: 'X' },
    ]);
  });

  it('reads a float cell with a date style as a date, from the null date', () => {
    const styles =
      '<number:date-style style:name="N36"><number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/></number:date-style>' +
      '<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N36"/>';
    const body = (nullDate: string) =>
      `${nullDate}${table('Sheet1', row(float(45306, 'table:style-name="ce1"') + float(2)))}`;
    const standard = parseOds(buildOds({ automaticStyles: styles, body: body('') }));
    expect(standard.date1904).toBeUndefined();
    expect(standard.sheets[0].data[0][0].value).toEqual(local(2024, 1, 15));
    expect(standard.sheets[0].data[0][1].value).toBe(2);
    expect(standard.sheets[0].styles?.['0-0']).toEqual({ numberFormat: 'yyyy-mm-dd' });

    const mac = parseOds(
      buildOds({
        automaticStyles: styles,
        body: body(
          '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>'
        ),
      })
    );
    expect(mac.date1904).toBe(true);
    expect(mac.sheets[0].data[0][0].value).toEqual(local(2028, 1, 16));
  });
});

describe('parseOds repeats, merges and limits', () => {
  it('expands repeated cells and rows that hold values and skips the empty filler', () => {
    const sheet = sheetOf(
      row(float(7, 'table:number-columns-repeated="3"') + empty(2) + text('x')) +
        row(float(1) + empty(16383), 'table:style-name="ro1" table:number-rows-repeated="2"') +
        row(empty(16384), 'table:style-name="ro1" table:number-rows-repeated="5"') +
        row(empty(4) + text('late')) +
        LIBREOFFICE_TAIL
    );
    expect(valuesOf(sheet)).toEqual([
      [7, 7, 7, null, null, 'x'],
      [1],
      [1],
      ...Array<undefined>(5),
      [null, null, null, null, 'late'],
    ]);
    expect(sheet.data[2][0].coordinate).toBe('A3');
    expect(sheet.data[0][4]).toMatchObject({ coordinate: 'E1', type: 'empty' });
    expect(Object.keys(sheet.data)).toEqual(['0', '1', '2', '8']);
  });

  it('gives every repeated date its own Date object', () => {
    const sheet = sheetOf(
      row(
        '<table:table-cell office:value-type="date" office:date-value="2024-05-06" table:number-columns-repeated="2"/>'
      )
    );
    const [first, second] = sheet.data[0];
    expect(first.value).toEqual(second.value);
    expect(first.value).not.toBe(second.value);
  });

  it('reads covered cells and spans as merged ranges', () => {
    const sheet = sheetOf(
      row(
        `<table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2" office:value-type="string"><text:p>Merged</text:p></table:table-cell>` +
          '<table:covered-table-cell/>' +
          text('C1')
      ) +
        row('<table:covered-table-cell table:number-columns-repeated="2"/>' + text('C2')) +
        row(
          empty() +
            '<table:table-cell table:number-columns-spanned="3"/><table:covered-table-cell table:number-columns-repeated="2"/>' +
            '<table:covered-table-cell office:value-type="float" office:value="4"/>'
        )
    );
    expect(sheet.mergeCells).toEqual(['A1:B2', 'B3:D3']);
    expect(valuesOf(sheet)).toEqual([
      ['Merged', null, 'C1'],
      [null, null, 'C2'],
      [null, null, null, null, 4],
    ]);
  });

  it('clips a span at the edge of the grid', () => {
    const sheet = sheetOf(
      row(text('x', 'table:number-columns-spanned="99999" table:number-rows-spanned="2"'))
    );
    expect(sheet.mergeCells).toEqual(['A1:XFD2']);
  });

  it('throws LIMIT_EXCEEDED quickly for a billion repeated values', () => {
    for (const cells of [
      row(float(1, 'table:number-columns-repeated="1000000000"')),
      row(float(1), 'table:number-rows-repeated="1000000000"'),
      row(text('x', 'table:number-columns-spanned="2" table:number-columns-repeated="1000000000"')),
    ]) {
      const started = performance.now();
      const error = failureOf(() => sheetOf(cells));
      expect(error.code).toBe('LIMIT_EXCEEDED');
      expect(error.limit).toBe('maxCells');
      expect(performance.now() - started).toBeLessThan(500);
    }
  });

  it('counts padding, repeats, merges and notes against maxCells', () => {
    const bytes = buildOds({
      body: table(
        'Sheet1',
        row(empty(9) + float(1)) + row(float(1, 'table:number-columns-repeated="5"'))
      ),
    });
    expect(parseOds(bytes, { maxCells: 15 }).sheets[0].data[1]).toHaveLength(5);
    expect(failureOf(() => parseOds(bytes, { maxCells: 14 })).limit).toBe('maxCells');

    const merges = buildOds({
      body: table(
        'Sheet1',
        row(empty(1, 'table:number-columns-spanned="2" table:number-columns-repeated="4"'))
      ),
    });
    expect(parseOds(merges, { maxCells: 4 }).sheets[0].mergeCells).toHaveLength(4);
    expect(failureOf(() => parseOds(merges, { maxCells: 3 })).code).toBe('LIMIT_EXCEEDED');
  });

  it('rejects values outside the grid of Excel', () => {
    const beyondRows = failureOf(() =>
      sheetOf(row(empty(), 'table:number-rows-repeated="1048576"') + row(float(1)))
    );
    expect(beyondRows.code).toBe('INVALID_FILE');
    expect(beyondRows.message).toMatch(/row 1048577 is outside the grid/);
    const beyondColumns = failureOf(() => sheetOf(row(empty(16384) + float(1))));
    expect(beyondColumns.code).toBe('INVALID_FILE');
    expect(beyondColumns.message).toMatch(/Cell 16385 of row 1/);
    expect(
      failureOf(() =>
        parseOds(buildOds({ body: table('Sheet1', row(empty(16384) + float(1))) }), {
          maxCells: Infinity,
        })
      ).code
    ).toBe('INVALID_FILE');
  });

  it('skips merges and notes past the grid without failing', () => {
    const sheet = parseOds(
      buildOds({
        body: table(
          'Sheet1',
          row(empty(), 'table:number-rows-repeated="1048576"') +
            row(
              '<table:table-cell table:number-columns-spanned="2"><office:annotation><text:p>n</text:p></office:annotation></table:table-cell>'
            )
        ),
      }),
      { notes: readNotes() }
    ).sheets[0];
    expect(sheet.mergeCells).toBeUndefined();
    expect(sheet.notes).toBeUndefined();
  });

  it('caps the expansion of repeated spaces by maxPartBytes', () => {
    const bytes = buildOds({
      body: table('Sheet1', row(text('<text:s text:c="600"/>').repeat(10))),
    });
    expect(parseOds(bytes).sheets[0].data[0][0].value).toHaveLength(600);
    const limited = failureOf(() => parseOds(bytes, { maxPartBytes: 5000 }));
    expect(limited.limit).toBe('maxPartBytes');
    expect(limited.message).toMatch(
      /Repeated spaces in text expand to \d+ characters, over the limit maxPartBytes of 5000/
    );
    const spaces = buildOds({ body: table('Sheet1', row(text('<text:s text:c="1000000000"/>'))) });
    const error = failureOf(() => parseOds(spaces));
    expect(error.code).toBe('LIMIT_EXCEEDED');
    expect(error.limit).toBe('maxPartBytes');
  });

  it('enforces maxSheets, maxPartBytes and maxTotalBytes', () => {
    const bytes = buildOds({ body: table('A', row(float(1))) + table('B', row(float(2))) });
    expect(failureOf(() => parseOds(bytes, { maxSheets: 1 })).limit).toBe('maxSheets');
    expect(failureOf(() => parseOds(bytes, { maxPartBytes: 100 })).limit).toBe('maxPartBytes');
    expect(failureOf(() => parseOds(bytes, { maxTotalBytes: 1000 })).limit).toBe('maxTotalBytes');
    expect(parseOds(bytes, { maxSheets: 2 }).sheets.map(sheet => sheet.name)).toEqual(['A', 'B']);
  });
});

describe('parseOds styles', () => {
  const automaticStyles =
    '<number:number-style style:name="N2"><number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>' +
    '<number:percentage-style style:name="N3"><number:number number:decimal-places="1" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>' +
    '<number:currency-style style:name="N4P0" style:volatile="true"><number:currency-symbol number:language="en" number:country="US">$</number:currency-symbol><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:currency-style>' +
    '<number:currency-style style:name="N4"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text><number:currency-symbol number:language="en" number:country="US">$</number:currency-symbol><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><style:map style:condition="value()&gt;=0" style:apply-style-name="N4P0"/></number:currency-style>' +
    '<number:date-style style:name="N5" number:automatic-order="true"><number:month number:style="long"/><number:text>/</number:text><number:day number:style="long"/><number:text>/</number:text><number:year/></number:date-style>' +
    '<number:time-style style:name="N6" number:truncate-on-overflow="false"><number:hours/><number:text>:</number:text><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long"/></number:time-style>' +
    '<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ffff00" fo:border="0.74pt solid #000000" style:text-align-source="fix" style:repeat-content="false" fo:wrap-option="wrap" style:vertical-align="middle"/><style:paragraph-properties fo:text-align="center" fo:margin-left="0in"/><style:text-properties fo:color="#c9211e" fo:font-size="14pt" fo:font-weight="bold" fo:font-style="italic" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color" style:text-line-through-style="solid" style:font-name="Liberation Serif"/></style:style>' +
    '<style:style style:name="ce2" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N2"/>' +
    '<style:style style:name="ce3" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N3"/>' +
    '<style:style style:name="ce4" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N4"/>' +
    '<style:style style:name="ce5" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N5"/>' +
    '<style:style style:name="ce6" style:family="table-cell" style:parent-style-name="Heading_20_1"/>' +
    '<style:style style:name="ce7" style:family="table-cell" style:parent-style-name="Good"><style:table-cell-properties fo:border-left="2.49pt solid #ff0000" fo:border-bottom="1.76pt dashed #000000" fo:border-top="0.74pt dotted #000000" fo:border-right="2.6pt double #0000ff" style:diagonal-bl-tr="0.74pt solid #000000" style:rotation-angle="45"/><style:text-properties fo:font-weight="normal"/></style:style>' +
    '<style:style style:name="ce8" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N6"><style:table-cell-properties style:rotation-angle="315" style:shrink-to-fit="true" style:text-align-source="value-type"/><style:paragraph-properties fo:text-align="end"/></style:style>' +
    '<style:style style:name="ce9" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties style:direction="ttb" fo:border="none" fo:background-color="transparent" style:diagonal-tl-br="1.76pt dash-dot #00ff00"/><style:paragraph-properties fo:text-align="start"/><style:text-properties fo:font-family="&apos;Comic Sans MS&apos;" fo:font-weight="700"/></style:style>' +
    '<style:style style:name="ce10" style:family="table-cell" style:parent-style-name="Missing"/>';

  const sheet = () =>
    sheetOf(
      row(
        text('Header', 'table:style-name="ce1"') +
          float(1234.5, 'table:style-name="ce2"') +
          float(0.125, 'table:style-name="ce3"') +
          float(-3, 'table:style-name="ce4"') +
          '<table:table-cell table:style-name="ce5" office:value-type="date" office:date-value="2024-03-04"/>' +
          text('Title', 'table:style-name="ce6"') +
          text('Good', 'table:style-name="ce7"') +
          '<table:table-cell table:style-name="ce8" office:value-type="time" office:time-value="PT30H"/>' +
          text('Down', 'table:style-name="ce9"') +
          text('Plain', 'table:style-name="ce10"')
      ),
      automaticStyles
    );

  it('reads automatic styles, their parents and their number styles', () => {
    const { styles, data } = sheet();
    expect(styles?.['0-0']).toEqual({
      bold: true,
      italic: true,
      underline: true,
      strike: true,
      color: '#C9211E',
      fontSize: 14,
      fontName: 'Liberation Serif',
      background: '#FFFF00',
      border: true,
      align: 'center',
      verticalAlign: 'middle',
      wrapText: true,
    });
    expect(styles?.['0-1']).toEqual({ numberFormat: '#,##0.00' });
    expect(styles?.['0-2']).toEqual({ numberFormat: '0.0%' });
    expect(styles?.['0-3']).toEqual({ numberFormat: '"$"#,##0.00;[Red]-"$"#,##0.00' });
    expect(styles?.['0-4']).toEqual({ numberFormat: 'mm/dd/yy' });
    expect(styles?.['0-5']).toEqual({ bold: true, color: '#000000', fontSize: 18 });
    expect(styles?.['0-6']).toEqual({
      color: '#006600',
      background: '#CCFFCC',
      textRotation: 45,
      border: {
        left: { style: 'thick', color: '#FF0000' },
        bottom: { style: 'mediumDashed' },
        top: { style: 'dotted' },
        right: { style: 'double', color: '#0000FF' },
        diagonal: { style: 'thin' },
        diagonalUp: true,
      },
    });
    expect(styles?.['0-7']).toEqual({
      numberFormat: '[h]:mm:ss',
      textRotation: -45,
      shrinkToFit: true,
    });
    expect(data[0][7].value).toEqual(local(1899, 12, 31, 6));
    expect(styles?.['0-8']).toEqual({
      bold: true,
      fontName: 'Comic Sans MS',
      align: 'left',
      textRotation: 255,
      border: { diagonal: { style: 'mediumDashDot', color: '#00FF00' }, diagonalDown: true },
    });
    expect(styles?.['0-9']).toBeUndefined();
  });

  it('gives each cell its own copy of a shared style', () => {
    const first = sheetOf(
      row(text('a', 'table:style-name="ce7" table:number-columns-repeated="2"')),
      automaticStyles
    );
    const styles = first.styles ?? {};
    expect(styles['0-0']).toEqual(styles['0-1']);
    expect(styles['0-0']).not.toBe(styles['0-1']);
    expect((styles['0-0'].border as { left: object }).left).not.toBe(
      (styles['0-1'].border as { left: object }).left
    );
  });

  it('falls back to the row and column default cell styles', () => {
    const result = sheetOf(
      row(empty() + float(5) + empty() + float(6)) +
        row(float(7) + empty() + float(8), 'table:default-cell-style-name="ce3"'),
      automaticStyles,
      '<table:table-column table:default-cell-style-name="ce2"/><table:table-column table:default-cell-style-name="ce1" table:number-columns-repeated="2"/><table:table-column table:number-columns-repeated="3"/>'
    );
    expect(result.styles?.['0-0']).toEqual({ numberFormat: '#,##0.00' });
    expect(result.styles?.['0-1']?.bold).toBe(true);
    expect(result.styles?.['0-2']?.bold).toBe(true);
    expect(result.styles?.['0-3']).toBeUndefined();
    expect(result.styles?.['1-0']).toEqual({ numberFormat: '0.0%' });
    expect(result.styles?.['1-1']).toEqual({ numberFormat: '0.0%' });
  });

  it('reads styled empty cells between values but not after the last one', () => {
    const result = sheetOf(
      row(empty(2, 'table:style-name="ce1"') + float(1) + empty(100, 'table:style-name="ce1"')),
      automaticStyles
    );
    expect(Object.keys(result.styles ?? {})).toEqual(['0-0', '0-1']);
    expect(result.data[0]).toHaveLength(3);
  });

  it('reads cells without styles.xml and with a parent loop', () => {
    const bytes = zipSync({
      mimetype: [strToU8(ODS_MIMETYPE), { level: 0 }],
      'content.xml': strToU8(
        buildContent(
          '<style:style style:name="a" style:family="table-cell" style:parent-style-name="b"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="b" style:family="table-cell" style:parent-style-name="a"/>',
          table('Sheet1', row(text('x', 'table:style-name="a"')))
        )
      ),
    });
    const result = parseOds(bytes).sheets[0];
    expect(result.styles?.['0-0']).toEqual({ bold: true });
  });
});

const buildContent = (automaticStyles: string, body: string) =>
  `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:automatic-styles>${automaticStyles}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`;

describe('parseOds layout', () => {
  const automaticStyles =
    '<style:style style:name="co2" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="1.4583in"/></style:style>' +
    '<style:style style:name="co3" style:family="table-column"><style:table-column-properties style:column-width="2.54cm"/></style:style>' +
    '<style:style style:name="ro2" style:family="table-row"><style:table-row-properties style:row-height="30pt" style:use-optimal-row-height="false"/></style:style>' +
    '<style:style style:name="ro3" style:family="table-row"><style:table-row-properties style:row-height="0.5in"/></style:style>' +
    '<style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style>';

  it('reads widths, heights, hidden rows and columns and outline groups for the used range', () => {
    const sheet = sheetOf(
      row(float(1) + float(2) + float(3) + float(4) + float(5), 'table:style-name="ro2"') +
        '<table:table-row-group>' +
        row(float(1), 'table:style-name="ro1" table:visibility="collapse"') +
        '<table:table-row-group>' +
        row(float(2), 'table:style-name="ro3" table:number-rows-repeated="2"') +
        '</table:table-row-group></table:table-row-group>' +
        '<table:table-header-rows>' +
        row(float(3), 'table:style-name="ro1" table:visibility="filter"') +
        '</table:table-header-rows>' +
        row(
          empty(),
          'table:style-name="ro2" table:visibility="collapse" table:number-rows-repeated="1048000"'
        ),
      automaticStyles,
      '<table:table-column table:style-name="co2"/>' +
        '<table:table-column-group><table:table-column table:style-name="co3" table:visibility="collapse"/>' +
        '<table:table-columns><table:table-column table:style-name="co1"/></table:table-columns></table:table-column-group>' +
        '<table:table-header-columns><table:table-column/></table:table-header-columns>' +
        '<table:table-column table:style-name="co2" table:visibility="collapse" table:number-columns-repeated="20000"/>'
    );
    expect(sheet.columnWidths).toEqual([20, 13.71, 12.19, undefined, 20]);
    expect(sheet.hiddenColumns).toEqual([1, 4]);
    expect(sheet.columnOutlineLevels).toEqual({ 1: 1, 2: 1 });
    expect(sheet.rowHeights).toEqual({ 0: 30, 2: 36, 3: 36 });
    expect(sheet.hiddenRows).toEqual([1, 4]);
    expect(sheet.rowOutlineLevels).toEqual({ 1: 1, 2: 2, 3: 2 });
  });

  it('reads no layout for an empty sheet and a hidden sheet state', () => {
    const workbook = parseOds(
      buildOds({
        automaticStyles,
        body:
          table('Visible', row(float(1))) +
          '<table:table table:name="Hidden" table:style-name="ta2"><table:table-column table:style-name="co2" table:visibility="collapse"/><table:table-row table:style-name="ro2"><table:table-cell/></table:table-row></table:table>',
      })
    );
    expect(workbook.sheets.map(sheet => [sheet.name, sheet.state])).toEqual([
      ['Visible', undefined],
      ['Hidden', 'hidden'],
    ]);
    expect(workbook.sheets[1]).toEqual({
      name: 'Hidden',
      state: 'hidden',
      data: [],
      validations: [],
    });
  });

  it('reads freeze panes from settings.xml', () => {
    const workbook = parseOds(
      buildOds({
        body:
          table('Sheet1', row(float(1))) +
          table('Two', row(float(1))) +
          table('Three', row(float(1))),
        settings: settingsXml(
          frozenTable('Sheet1', 1, 0) +
            frozenTable('Two', 2, 3) +
            frozenTable('Three', 0, 0) +
            '<config:config-item-map-entry config:name="Missing"><config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="VerticalSplitPosition" config:type="int">-4</config:config-item></config:config-item-map-entry>'
        ),
      })
    );
    expect(workbook.sheets.map(sheet => sheet.freezePane)).toEqual([
      { row: 1 },
      { row: 2, col: 3 },
      undefined,
    ]);
  });

  it('ignores a split that is not frozen and broken settings', () => {
    const split = settingsXml(
      '<config:config-item-map-entry config:name="Sheet1"><config:config-item config:name="HorizontalSplitMode" config:type="short">1</config:config-item><config:config-item config:name="HorizontalSplitPosition" config:type="int">200</config:config-item></config:config-item-map-entry>'
    );
    expect(
      parseOds(buildOds({ body: table('Sheet1', row(float(1))), settings: split })).sheets[0]
        .freezePane
    ).toBeUndefined();
    expect(
      parseOds(
        buildOds({
          body: table('Sheet1', row(float(1))),
          extra: { 'settings.xml': '<office:document-settings/>' },
        })
      ).sheets[0].freezePane
    ).toBeUndefined();
  });
});

describe('parseOds notes and metadata', () => {
  const body = table(
    'Sheet1',
    row(
      `<table:table-cell office:value-type="float" office:value="1"><office:annotation office:display="true" svg:width="1in"><dc:creator> Ann </dc:creator><dc:date>2024-01-01T00:00:00</dc:date><text:p>First line</text:p><text:p>second <text:span>line</text:span></text:p></office:annotation><text:p>1</text:p></table:table-cell>` +
        `<table:table-cell><office:annotation><text:p>On an empty cell</text:p></office:annotation></table:table-cell>` +
        `<table:table-cell table:number-columns-repeated="2"><office:annotation/></table:table-cell>`
    )
  );

  it('reads annotations as notes when readNotes() is passed', () => {
    const sheet = parseOds(buildOds({ body }), { notes: readNotes() }).sheets[0];
    expect(sheet.notes).toEqual([
      { cell: 'A1', text: 'First line\nsecond line', author: 'Ann', visible: true },
      { cell: 'B1', text: 'On an empty cell' },
      { cell: 'C1', text: '' },
      { cell: 'D1', text: '' },
    ]);
    expect(sheet.data[0]).toHaveLength(1);
  });

  it('leaves notes out by default and rejects an option that is not readNotes()', () => {
    expect(parseOds(buildOds({ body })).sheets[0].notes).toBeUndefined();
    expect(() => parseOds(buildOds({ body }), { notes: readTables() as never })).toThrow(
      expect.objectContaining({
        code: 'INVALID_INPUT',
        message: 'Create notes with readNotes() from excel-bridge',
      })
    );
  });

  it('reads the document properties from meta.xml', () => {
    const workbook = parseOds(
      buildOds({
        body,
        meta: metaXml(
          '<meta:initial-creator>Ann</meta:initial-creator><dc:creator>Bob</dc:creator><meta:creation-date>2024-01-02T03:04:05</meta:creation-date><dc:date>2024-02-03T04:05:06</dc:date><dc:title>Report</dc:title><dc:subject> </dc:subject><meta:generator>LibreOffice</meta:generator>'
        ),
      })
    );
    expect(workbook.metadata).toEqual({
      creator: 'Ann',
      created: '2024-01-02T03:04:05',
      modified: '2024-02-03T04:05:06',
      title: 'Report',
    });
    expect(
      parseOds(buildOds({ body, meta: metaXml('<dc:creator>Bob</dc:creator>') })).metadata
    ).toEqual({ creator: 'Bob' });
    expect(parseOds(buildOds({ body })).metadata).toEqual({});
  });
});

describe('parseOds input checks', () => {
  it('names a sheet without a name by its position', () => {
    const workbook = parseOds(
      buildOds({
        body: '<table:table><table:table-row><table:table-cell/></table:table-row></table:table>',
      })
    );
    expect(workbook.sheets[0].name).toBe('Sheet1');
  });

  it.each([
    [
      'a file that is not a ZIP',
      new TextEncoder().encode('not a zip'),
      'INVALID_FILE',
      /Unable to extract ZIP/,
    ],
    [
      'a ZIP without content.xml',
      zipSync({ 'a.txt': strToU8('a') }),
      'INVALID_FILE',
      /no content.xml/,
    ],
    ['an .xlsx file', createExcelFileBuffer([['a']]), 'INVALID_FILE', /no content.xml/],
    [
      'a text document',
      zipSync({
        'content.xml': strToU8(
          '<office:document-content><office:body><office:text/></office:body></office:document-content>'
        ),
      }),
      'INVALID_FILE',
      /does not hold a spreadsheet/,
    ],
    [
      'malformed XML',
      zipSync({ 'content.xml': strToU8('<office:document-content><office:body>') }),
      'INVALID_FILE',
      /content.xml: Malformed XML/,
    ],
    [
      'a DOCTYPE',
      zipSync({ 'content.xml': strToU8('<!DOCTYPE x [<!ENTITY a "b">]><x/>') }),
      'INVALID_FILE',
      /DOCTYPE/,
    ],
    [
      'an empty content.xml',
      zipSync({ 'content.xml': strToU8('<!-- nothing -->') }),
      'INVALID_FILE',
      /no root element/,
    ],
    [
      'an encrypted file',
      zipSync({
        'META-INF/manifest.xml': strToU8(
          '<manifest:manifest><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data/></manifest:file-entry></manifest:manifest>'
        ),
        'content.xml': strToU8('garbage'),
      }),
      'UNSUPPORTED',
      /encrypted with a password/,
    ],
  ])('rejects %s', (_, bytes, code, message) => {
    const error = failureOf(() => parseOds(bytes));
    expect(error.code).toBe(code);
    expect(error.message).toMatch(message);
    expect(error.message).toMatch(/^Failed to parse \.ods file: /);
  });

  it('rejects input that is not bytes and bad limits', async () => {
    expect(() => parseOds('nope' as unknown as Uint8Array)).toThrow(
      expect.objectContaining({
        code: 'INVALID_INPUT',
        message: 'Expected a Uint8Array or an ArrayBuffer with the .ods bytes',
      })
    );
    expect(() => parseOds(new Uint8Array(), { maxCells: 0 })).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
    await expect(parseOdsFromFile({} as Blob)).rejects.toMatchObject({ code: 'INVALID_INPUT' });
    await expect(parseOdsFromFile(null as unknown as Blob)).rejects.toMatchObject({
      code: 'INVALID_INPUT',
    });
  });

  it('reads a Blob, a File and an ArrayBuffer', async () => {
    const bytes = buildOds({ body: table('Sheet1', row(float(42))) });
    expect((await parseOdsFromFile(new Blob([bytes as BlobPart]))).sheets[0].data[0][0].value).toBe(
      42
    );
    expect(
      (await parseOdsFromFile(new File([bytes as BlobPart], 'a.ods'), { maxCells: 10 })).sheets
    ).toHaveLength(1);
    expect(parseOds(bytes.slice().buffer).sheets[0].data[0][0].value).toBe(42);
  });

  it('reads styles.xml lazily and ignores a broken one only when it is not needed', () => {
    const bytes = zipSync({
      'content.xml': strToU8(
        buildContent(
          '',
          '<table:table table:name="Sheet1"><table:table-column/>' +
            row(float(1), '') +
            '</table:table>'
        )
      ),
      'styles.xml': strToU8('<broken'),
    });
    expect(parseOds(bytes).sheets[0].data[0][0].value).toBe(1);
    const needsStyles = zipSync({
      'content.xml': strToU8(
        buildContent('', table('Sheet1', row(float(1, 'table:style-name="Good"'))))
      ),
      'styles.xml': strToU8('<broken'),
    });
    expect(failureOf(() => parseOds(needsStyles)).message).toMatch(/styles.xml: Malformed XML/);
  });

  it('keeps the library stylesheet of a LibreOffice file out of plain cells', () => {
    const bytes = buildOds({
      body: table('Sheet1', row(float(1, 'table:style-name="Default"'))),
      styles: LIBREOFFICE_STYLES,
    });
    expect(parseOds(bytes).sheets[0].styles).toBeUndefined();
  });
});
