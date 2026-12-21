import { describe, expect, it } from 'vitest';
import { strToU8 } from 'fflate';
import {
  ExcelWriter,
  createExcelWorkbookStream,
  parseExcel,
  readStreamStyles,
  streamSheetRows,
  streamToBuffer,
} from '../src';
import type { CellStyle, ExcelData, StreamedRow, StreamSheetRowsOptions, StyledCell } from '../src';
import { fixture } from './helpers/read';
import { SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';
import { chunksOf, reorderZip, webStreamOf } from './helpers/local-zip';

const collect = async <Row>(rows: AsyncIterable<Row>): Promise<Row[]> => {
  const collected: Row[] = [];
  for await (const row of rows) collected.push(row);
  return collected;
};

const styledSheet: ExcelData = {
  data: [
    ['Name', 'Joined', 'Score', 'Note'],
    ['Ann', new Date(2024, 0, 15), 12.5, 'wrapped text'],
    ['Bob', new Date(2023, 6, 1), { formula: 'C2*2', result: 25 }, null],
    [],
    [null, 'kept', 3, 'locked off'],
  ],
  styles: {
    '0-0': { bold: true, background: '#4472C4', color: '#FFFFFF', border: true },
    '0-1': { italic: true, underline: true, strike: true, fontSize: 14, fontName: 'Arial' },
    '1-1': { numberFormat: 'yyyy-mm-dd', align: 'center', verticalAlign: 'middle' },
    '1-2': { numberFormat: '#,##0.00', border: { bottom: { style: 'double', color: '#FF0000' } } },
    '1-3': { wrapText: true, indent: 2, textRotation: 45 },
    '2-3': { background: '#FFEB84', shrinkToFit: true },
    '4-3': { locked: false, hidden: true },
    '4-0': { border: { diagonal: { style: 'thin' }, diagonalUp: true } },
  },
  options: { rowHeights: { 1: 30 }, hiddenRows: [2, 3], rowOutlineLevels: { 1: 1, 3: 2 } },
};

const workbook = () => new ExcelWriter().createWorkbookBuffer([styledSheet]);

const expectedStyled = (bytes: Uint8Array, sheet = 0) => {
  const parsed = parseExcel(bytes).sheets[sheet];
  return parsed.data
    .map((cells, index) => ({
      index,
      cells: cells.map(cell => {
        const style = parsed.styles?.[`${index}-${cell.columnIndex}`];
        return style ? { ...cell, style } : cell;
      }),
    }))
    .filter(row => row.cells !== undefined);
};

const modes: Array<
  [
    string,
    (bytes: Uint8Array, options: StreamSheetRowsOptions) => AsyncIterable<StreamedRow<StyledCell>>,
  ]
> = [
  ['bytes', (bytes, options) => streamSheetRows(bytes, { ...options, styles: readStreamStyles() })],
  [
    'a Blob',
    (bytes, options) =>
      streamSheetRows(new Blob([bytes as BlobPart]), { ...options, styles: readStreamStyles() }),
  ],
  [
    'a one-way ReadableStream',
    (bytes, options) =>
      streamSheetRows(webStreamOf(bytes, 512), { ...options, styles: readStreamStyles() }),
  ],
  [
    'a one-way stream with the sheet first',
    (bytes, options) =>
      streamSheetRows(chunksOf(reorderZip(bytes, ['xl/worksheets/sheet1.xml']), 300), {
        ...options,
        styles: readStreamStyles(),
      }),
  ],
];

describe('streamSheetRows with styles', () => {
  it.each(modes)('gives each cell the style ExcelReader reads, from %s', async (_, read) => {
    const bytes = workbook();

    expect(await collect(read(bytes, {}))).toEqual(expectedStyled(bytes));
  });

  it.each(['exceljs-report.xlsx', 'sheetjs-report.xlsx', 'hucre-report.xlsx'])(
    'matches ExcelReader styles in %s, from bytes and from a one-way stream',
    async name => {
      const bytes = fixture(name);
      const expected = expectedStyled(bytes);

      expect(await collect(streamSheetRows(bytes, { styles: readStreamStyles() }))).toEqual(
        expected
      );
      expect(
        await collect(streamSheetRows(chunksOf(bytes, 1000), { styles: readStreamStyles() }))
      ).toEqual(expected);
    }
  );

  it('resolves theme colours, waiting for a theme that arrives after the sheet', async () => {
    const theme = `<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`;
    const styles = `<?xml version="1.0"?><styleSheet xmlns="${SPREADSHEET_NS}"><fonts count="2"><font/><font><b/><color theme="4"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor theme="4" tint="0.5"/></patternFill></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0"/></cellXfs></styleSheet>`;
    const bytes = buildXlsx(
      '<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData>',
      { 'xl/theme/theme1.xml': strToU8(theme) },
      { styles }
    );
    const late = reorderZip(bytes, ['xl/worksheets/sheet1.xml'], ['xl/theme/theme1.xml']);
    const expected: CellStyle = { bold: true, color: '#4472C4', background: '#A2B9E2' };

    for (const input of [bytes, chunksOf(late, 64)]) {
      const [row] = await collect(streamSheetRows(input, { styles: readStreamStyles() }));
      expect(row.cells[0].style).toEqual(expected);
    }
    expect(parseExcel(bytes).sheets[0].styles?.['0-0']).toEqual(expected);
  });

  it('gives every cell its own copy of a shared style', async () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      { data: [['a', 'b']], styles: { '0-0': { bold: true }, '0-1': { bold: true } } },
    ]);
    const [row] = await collect(streamSheetRows(bytes, { styles: readStreamStyles() }));
    row.cells[0].style!.bold = false;

    expect(row.cells[1].style).toMatchObject({ bold: true });
  });

  it('reads styles of a file written by the streaming writer', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([
        { rows: [['Head'], [new Date(2024, 0, 1)]], styles: { '0-0': { bold: true } } },
      ])
    );
    const rows = await collect(
      streamSheetRows(chunksOf(bytes, 100), { styles: readStreamStyles() })
    );

    expect(rows[0].cells[0].style).toEqual(parseExcel(bytes).sheets[0].styles?.['0-0']);
    expect(rows[0].cells[0].style).toMatchObject({ bold: true });
    expect(rows[1].cells[0]).toMatchObject({ type: 'date' });
    expect(rows[1].cells[0].style).toBeUndefined();
  });
});

describe('streamSheetRows with rowLayout', () => {
  it.each(modes)(
    'adds the height, hidden flag and outline level of each row, from %s',
    async (_, read) => {
      const rows = await collect(read(workbook(), { rowLayout: true }));

      expect(
        rows.map(({ index, height, hidden, outlineLevel }) => ({
          index,
          height,
          hidden,
          outlineLevel,
        }))
      ).toEqual([
        { index: 0, height: undefined, hidden: undefined, outlineLevel: undefined },
        { index: 1, height: 30, hidden: undefined, outlineLevel: 1 },
        { index: 2, height: undefined, hidden: true, outlineLevel: undefined },
        { index: 3, height: undefined, hidden: true, outlineLevel: 2 },
        { index: 4, height: undefined, hidden: undefined, outlineLevel: undefined },
      ]);
      expect(rows[3].cells).toEqual([]);
      expect(Object.keys(rows[0])).toEqual(['index', 'cells']);
    }
  );

  it('matches the layout ExcelReader reads', async () => {
    const bytes = workbook();
    const sheet = parseExcel(bytes).sheets[0];
    const rows = await collect(streamSheetRows(bytes, { rowLayout: true }));

    expect(
      Object.fromEntries(rows.filter(row => row.height).map(row => [row.index, row.height]))
    ).toEqual(sheet.rowHeights);
    expect(rows.filter(row => row.hidden).map(row => row.index)).toEqual(sheet.hiddenRows);
    expect(
      Object.fromEntries(
        rows.filter(row => row.outlineLevel).map(row => [row.index, row.outlineLevel])
      )
    ).toEqual(sheet.rowOutlineLevels);
  });

  it('ignores a height without customHeight and out-of-range outline levels', async () => {
    const bytes = buildXlsx(
      '<sheetData><row r="1" ht="20"><c r="A1"><v>1</v></c></row><row r="2" ht="999" customHeight="1" outlineLevel="9"><c r="A2"><v>2</v></c></row><row r="3" hidden="0"/></sheetData>'
    );
    const rows = await collect(streamSheetRows(bytes, { rowLayout: true }));

    expect(rows.map(row => Object.keys(row))).toEqual([
      ['index', 'cells'],
      ['index', 'cells'],
    ]);
  });
});

describe('streamSheetRows default output', () => {
  it('has no style or layout keys unless asked for', async () => {
    const bytes = workbook();
    const rows = await collect(streamSheetRows(bytes));

    expect(rows).toEqual(
      parseExcel(bytes)
        .sheets[0].data.map((cells, index) => ({ index, cells }))
        .filter(row => row.cells !== undefined)
    );
    expect(rows.flatMap(row => row.cells).some(cell => 'style' in cell)).toBe(false);
    expect(rows.every(row => Object.keys(row).join() === 'index,cells')).toBe(true);
  });

  it('rejects styles not made by readStreamStyles() and a non-boolean rowLayout', async () => {
    const bytes = workbook();

    await expect(collect(streamSheetRows(bytes, { styles: {} as never }))).rejects.toMatchObject({
      code: 'INVALID_INPUT',
      message: 'Create styles with readStreamStyles() from excel-bridge',
    });
    await expect(
      collect(streamSheetRows(chunksOf(bytes, 100), { rowLayout: 'yes' as never }))
    ).rejects.toThrow('rowLayout must be true or false');
  });
});
