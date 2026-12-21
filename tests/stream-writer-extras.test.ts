import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync, zlibSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  createExcelWorkbookStream,
  dataValidation,
  image,
  note,
  parseExcel,
  readNotes,
  readTables,
  sheetRules,
  streamSheetRows,
  streamToBuffer,
  table,
} from '../src';
import type { CellValue, ConditionalFormat, ExcelData, StreamingSheetInput } from '../src';

const crcTable = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
const crc32 = (bytes: Uint8Array) => {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
};
const uint32 = (value: number) => [
  (value >>> 24) & 0xff,
  (value >>> 16) & 0xff,
  (value >>> 8) & 0xff,
  value & 0xff,
];
const chunk = (type: string, data: number[]) => {
  const typed = [...type].map(character => character.charCodeAt(0)).concat(data);
  return [...uint32(data.length), ...typed, ...uint32(crc32(Uint8Array.from(typed)))];
};
const png = (width: number, height: number) =>
  Uint8Array.from([
    0x89,
    0x50,
    0x4e,
    0x47,
    0x0d,
    0x0a,
    0x1a,
    0x0a,
    ...chunk('IHDR', [...uint32(width), ...uint32(height), 8, 2, 0, 0, 0]),
    ...chunk('IDAT', [...zlibSync(new Uint8Array(height * (1 + width * 3)))]),
    ...chunk('IEND', []),
  ]);

const rows = (): CellValue[][] => [
  ['Region', 'Units', 'Revenue'],
  ['North', 10, 100],
  ['South', 20, 250],
  ['East', 5, 40],
];

const rules: ConditionalFormat[] = [
  {
    type: 'cellValue',
    range: 'B2:B4',
    operator: 'greaterThan',
    value: 8,
    style: { background: '#FFC7CE', color: '#9C0006' },
  },
  { type: 'expression', range: 'A2:C4', formula: '$C2>200', style: { bold: true } },
  { type: 'colorScale', range: 'C2:C4', colors: ['#F8696B', '#63BE7B'] },
  { type: 'dataBar', range: 'B2:B4' },
  { type: 'iconSet', range: 'C2:C4', iconSet: '3Arrows' },
];

const files = (bytes: Uint8Array): Record<string, string> =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes))
      .filter(([path]) => !path.startsWith('xl/media/') && path !== 'docProps/core.xml')
      .map(([path, content]) => [path, strFromU8(content)])
  );

const stream = (sheets: StreamingSheetInput[]) =>
  streamToBuffer(createExcelWorkbookStream(sheets, { creator: 'Excel Bridge' }));

const collect = async (generator: AsyncGenerator<Uint8Array>) => {
  const chunks: Uint8Array[] = [];
  for await (const part of generator) chunks.push(part);
  return chunks;
};

async function* lazyRows(count: number, produced: { rows: number }) {
  yield ['Id', 'Name', 'Value'] as CellValue[];
  for (let id = 1; id <= count; id++) {
    produced.rows = id;
    yield [id, `Row ${id} ${'x'.repeat(40)}`, id * 2];
  }
}

describe('Streaming writer extras', () => {
  it('writes notes, tables, validations, conditional formats and images like ExcelWriter', async () => {
    const picture = png(4, 3);
    const writerSheets: ExcelData[] = [
      {
        data: [...rows(), ['Total', null, null]],
        notes: [note('C1', 'Gross revenue', { author: 'Ann' }), note('A2', 'Biggest region')],
        tables: [
          table('A1:C5', {
            name: 'Sales',
            totalsRow: { Units: 'sum', Region: { label: 'Total' } },
          }),
        ],
        validations: [
          dataValidation.list('A2:A4', ['North', 'South', 'East']),
          dataValidation.wholeNumber('B2:B4', 'between', 0, 100),
        ],
        conditionalFormats: rules,
        images: [image(picture, 'E2'), image(picture, 'E6:F8', { name: 'Logo' })],
        options: { name: 'Sales' },
      },
      {
        data: [['Key'], ['a']],
        notes: [note('A1', 'Second sheet')],
        conditionalFormats: [
          { type: 'expression', range: 'A2', formula: 'LEN(A2)>0', style: { italic: true } },
        ],
        options: { name: 'Other' },
      },
    ];
    const streamed = await stream([
      {
        name: 'Sales',
        rows: [...rows(), ['Total', null, null]],
        notes: writerSheets[0].notes,
        tables: writerSheets[0].tables,
        rules: sheetRules({
          validations: writerSheets[0].validations,
          conditionalFormats: rules,
        }),
        images: writerSheets[0].images,
      },
      {
        name: 'Other',
        rows: [['Key'], ['a']],
        notes: writerSheets[1].notes,
        rules: sheetRules({ conditionalFormats: writerSheets[1].conditionalFormats }),
      },
    ]);

    const expected = files(new ExcelWriter().createWorkbookBuffer(writerSheets));
    const actual = files(streamed);
    expect(Object.keys(actual).sort()).toEqual(Object.keys(expected).sort());
    for (const path of Object.keys(expected)) {
      if (path === 'xl/worksheets/sheet1.xml' || path === 'xl/worksheets/sheet2.xml') {
        expect(actual[path].replace(/\s+/g, ''), path).toBe(expected[path].replace(/\s+/g, ''));
      } else if (path !== 'docProps/app.xml') {
        expect(actual[path], path).toBe(expected[path]);
      }
    }
    for (const xml of Object.values(actual)) expect(XMLValidator.validate(xml)).toBe(true);
  });

  it('reads the streamed notes, tables and rules back', async () => {
    const bytes = await stream([
      {
        name: 'Sales',
        rows: rows(),
        notes: [note('B1', 'Units sold')],
        tables: [table('A1:C', { name: 'Sales' })],
        rules: sheetRules({
          validations: [dataValidation.decimal('C2:C4', 'greaterThanOrEqual', 0)],
          conditionalFormats: rules.slice(0, 2),
        }),
      },
    ]);

    const [sheet] = parseExcel(bytes, { notes: readNotes(), tables: readTables() }).sheets;
    expect(sheet.notes).toEqual([{ cell: 'B1', text: 'Units sold' }]);
    expect(sheet.tables).toEqual([{ name: 'Sales', range: 'A1:C4' }]);
    expect(sheet.validations).toEqual([
      expect.objectContaining({ range: 'C2:C4', type: 'decimal', operator: 'greaterThanOrEqual' }),
    ]);
    expect(sheet.conditionalFormats).toEqual([
      expect.objectContaining({ type: 'cellValue', range: 'B2:B4' }),
      expect.objectContaining({ type: 'expression', range: 'A2:C4' }),
    ]);
  });

  it('writes the note and table parts after the sheet and its relationships', async () => {
    const bytes = await stream([
      {
        rows: rows(),
        notes: [note('A1', 'Hi')],
        tables: [table('A1:C', { name: 'Sales' })],
        hyperlinks: [{ range: 'A2', url: 'https://example.com' }],
        images: [image(png(2, 2), 'E1')],
      },
    ]);
    const paths = Object.keys(unzipSync(bytes));
    const sheet = paths.indexOf('xl/worksheets/sheet1.xml');

    expect(paths[0]).toBe('[Content_Types].xml');
    expect(paths.indexOf('xl/media/image1.png')).toBeLessThan(sheet);
    expect(paths.slice(sheet, sheet + 5)).toEqual([
      'xl/worksheets/sheet1.xml',
      'xl/worksheets/_rels/sheet1.xml.rels',
      'xl/comments1.xml',
      'xl/drawings/vmlDrawing1.vml',
      'xl/tables/table1.xml',
    ]);
  });

  it('fixes the end of an open table once the rows are streamed', async () => {
    const produced = { rows: 0 };
    const bytes = await stream([
      { name: 'Big', rows: lazyRows(2500, produced), tables: [table('A1:C', { name: 'Big' })] },
    ]);
    const parts = files(bytes);

    expect(parts['xl/tables/table1.xml']).toContain('ref="A1:C2501"');
    expect(parts['xl/tables/table1.xml']).toContain('<autoFilter ref="A1:C2501"/>');
    expect(parts['xl/tables/table1.xml']).toContain('<tableColumn id="2" name="Name"/>');
  });

  it('keeps memory flat: the rows are written before the source ends', async () => {
    const produced = { rows: 0 };
    const seen: number[] = [];
    const chunks = createExcelWorkbookStream([
      {
        rows: lazyRows(20_000, produced),
        tables: [table('A1:C', { name: 'Rows', totalsRow: { Value: 'sum' } })],
        notes: [note('A1', 'Header')],
      },
    ]);
    for (let next = await chunks.next(); !next.done; next = await chunks.next()) {
      seen.push(produced.rows);
    }

    expect(seen.some(count => count > 0 && count < 20_000)).toBe(true);
  });

  it('matches ExcelWriter for an open table, with and without a totals row', async () => {
    for (const totalsRow of [undefined, { Units: 'sum' as const, Region: { label: 'Total' } }]) {
      const tables = [table('A1:C', { name: 'Sales', ...(totalsRow ? { totalsRow } : {}) })];
      const writer = files(new ExcelWriter().createWorkbookBuffer([{ data: rows(), tables }]));
      const streamed = files(await stream([{ rows: rows(), tables }]));

      expect(streamed['xl/tables/table1.xml']).toBe(writer['xl/tables/table1.xml']);
      expect(streamed['xl/worksheets/sheet1.xml'].replace(/\s+/g, '')).toBe(
        writer['xl/worksheets/sheet1.xml'].replace(/\s+/g, '')
      );
    }
  });

  it('appends the totals row of an open table below the last streamed row', async () => {
    const bytes = await stream([
      {
        rows: rows(),
        tables: [
          table('A1:C', { name: 'Sales', totalsRow: { Units: 'sum', Region: { label: 'Total' } } }),
        ],
      },
    ]);
    const [sheet] = parseExcel(bytes, { tables: readTables() }).sheets;

    expect(sheet.tables?.[0].range).toBe('A1:C5');
    expect(sheet.data[4][0].value).toBe('Total');
    expect(sheet.data[4][1].formula).toBe('SUBTOTAL(109,Sales[Units])');
  });

  it('fills the empty totals cells of a closed table as they stream, keeping given values', async () => {
    const bytes = await stream([
      {
        rows: [...rows(), [null, 'given', null]],
        tables: [
          table('A1:C5', {
            name: 'Sales',
            totalsRow: { Units: 'sum', Revenue: 'max', Region: { label: 'Sum' } },
          }),
        ],
      },
    ]);
    const [sheet] = parseExcel(bytes).sheets;

    expect(sheet.data[4].map(cell => cell.formula ?? cell.value)).toEqual([
      'Sum',
      'given',
      'SUBTOTAL(104,Sales[Revenue])',
    ]);
  });

  it('writes the totals row of a closed table that ends below the streamed rows', async () => {
    const tables = [table('A1:C8', { name: 'Sales', totalsRow: { Revenue: 'average' } })];
    const writer = files(new ExcelWriter().createWorkbookBuffer([{ data: rows(), tables }]));
    const streamed = files(await stream([{ rows: rows(), tables }]));

    expect(streamed['xl/worksheets/sheet1.xml'].replace(/\s+/g, '')).toBe(
      writer['xl/worksheets/sheet1.xml'].replace(/\s+/g, '')
    );
    expect(streamed['xl/worksheets/sheet1.xml']).toContain(
      '<row r="8"><c r="C8"><f>SUBTOTAL(101,Sales[Revenue])</f></c></row>'
    );
  });

  it('merges the totals rows of side-by-side open tables with a trailing layout row', async () => {
    const bytes = await stream([
      {
        rows: [
          ['A', 'B', null, 'C', 'D'],
          [1, 2, null, 3, 4],
        ],
        rowHeights: { 2: 30 },
        tables: [
          table('A1:B', { name: 'Left', totalsRow: { A: 'sum' } }),
          table('D1:E', { name: 'Right', totalsRow: { D: 'count', C: { label: 'n' } } }),
        ],
      },
    ]);
    const sheetXml = files(bytes)['xl/worksheets/sheet1.xml'];

    expect(sheetXml).toContain(
      '<row r="3" ht="30" customHeight="1"><c r="A3"><f>SUBTOTAL(109,Left[A])</f></c><c r="D3" t="inlineStr"><is><t>n</t></is></c><c r="E3"><f>SUBTOTAL(103,Right[D])</f></c></row>'
    );
  });

  it('validates the header from the streamed header row', async () => {
    const produced = { rows: 0 };
    async function* badHeader() {
      yield ['Region', 42, 'Revenue'] as CellValue[];
      for (let id = 1; id < 1000; id++) {
        produced.rows = id;
        yield ['x', id, id];
      }
    }

    await expect(
      collect(
        createExcelWorkbookStream([{ rows: badHeader(), tables: [table('A1:C', { name: 'T' })] }])
      )
    ).rejects.toThrow('Table "T" needs a text header in B1');
    expect(produced.rows).toBe(0);

    await expect(
      stream([{ rows: [['A', 'a']], tables: [table('A1:B', { name: 'T' })] }])
    ).rejects.toThrow('Table "T" has two columns named "a"');
    await expect(
      stream([
        {
          rows: [
            ['A', 'B'],
            [1, 2],
          ],
          tables: [table('A1:B', { name: 'T', totalsRow: { C: 'sum' } })],
        },
      ])
    ).rejects.toThrow('Table "T" has no column "C"');
  });

  it('rejects a table whose header row is never streamed, or with no data row', async () => {
    await expect(
      stream([{ rows: [['a']], tables: [table('A3:B6', { name: 'Late' })] }])
    ).rejects.toThrow('Table "Late" needs a text header in A3');
    await expect(
      stream([{ rows: [['A', 'B']], tables: [table('A1:B', { name: 'Short' })] }])
    ).rejects.toThrow('Table "Short" needs at least 2 rows: a header and a data row');
    await expect(
      stream([{ rows: [], tables: [table('A2:B', { name: 'Empty', totalsRow: { A: 'sum' } })] }])
    ).rejects.toThrow('needs at least 3 rows');
  });

  it('rejects clashing tables before yielding anything', async () => {
    const first = (sheet: StreamingSheetInput) => createExcelWorkbookStream([sheet]).next();

    await expect(
      first({ rows: rows(), tables: [table('A1:C', { name: 'T' }), table('B2:D9', { name: 'U' })] })
    ).rejects.toThrow('Table "U" overlaps another table');
    await expect(
      first({ rows: rows(), mergeCells: ['A2:B2'], tables: [table('A1:C', { name: 'T' })] })
    ).rejects.toThrow('Table "T" overlaps merged cells A2:B2');
    await expect(
      first({
        rows: rows(),
        autoFilter: { range: 'A1:C4' },
        tables: [table('A1:C4', { name: 'T' })],
      })
    ).rejects.toThrow('Table "T" overlaps the sheet autoFilter');
    await expect(
      createExcelWorkbookStream([
        { rows: rows(), tables: [table('A1:C', { name: 'T' })] },
        { rows: rows(), tables: [table('A1:C', { name: 't' })] },
      ]).next()
    ).rejects.toThrow('Two tables are named "t"');
    await expect(first({ rows: rows(), tables: [{} as never] })).rejects.toThrow(
      'Create each entry of tables with table()'
    );
  });

  it('rejects an open table that grows into merged cells once its end is known', async () => {
    await expect(
      stream([{ rows: rows(), mergeCells: ['A4:B4'], tables: [table('A1:C', { name: 'T' })] }])
    ).rejects.toThrow('Table "T" overlaps merged cells A4:B4');
  });

  it('rejects invalid rules and notes where they are made or before yielding anything', async () => {
    const first = (sheet: Partial<StreamingSheetInput>) =>
      createExcelWorkbookStream([{ rows: rows(), ...sheet }]).next();

    expect(() => sheetRules({ validations: [{ range: 'A1', type: 'list' }] })).toThrow(
      'Validation at A1 needs formula1'
    );
    expect(() =>
      sheetRules({
        conditionalFormats: [{ type: 'iconSet', range: 'A1', iconSet: 'nope' as never }],
      })
    ).toThrow('Unknown icon set "nope" at A1');
    expect(() =>
      sheetRules({
        conditionalFormats: [
          { type: 'cellValue', range: 'A1', operator: 'between', value: 1, style: {} },
        ],
      })
    ).toThrow('Conditional format at A1 needs value2');
    await expect(first({ rules: [] as never })).rejects.toThrow(
      'Create sheetRules with sheetRules() from excel-bridge'
    );
    await expect(first({ notes: [note('A1', 'a'), note('a1', 'b')] })).rejects.toThrow(
      'Two notes on cell A1'
    );
  });

  it('copies the rules given to sheetRules()', () => {
    const validations = [dataValidation.list('A2:A9', ['x', 'y'])];
    const part = sheetRules({ validations, conditionalFormats: rules });
    validations[0].range = 'Z1';

    expect(part.validations[0].range).toBe('A2:A9');
    expect(part.conditionalFormats).toEqual(rules);
    expect(part.conditionalFormats[0]).not.toBe(rules[0]);
    expect(sheetRules({})).toMatchObject({ validations: [], conditionalFormats: [] });
  });

  it('writes the same bytes as before when the new options are unused', async () => {
    const plain = await stream([{ rows: rows() }]);
    const empty = await stream([{ rows: rows(), notes: [], tables: [], rules: sheetRules({}) }]);

    expect(files(empty)).toEqual(files(plain));
  });

  it('reads a streamed table workbook back from a one-way stream', async () => {
    const bytes = await stream([
      {
        name: 'Sales',
        rows: rows(),
        tables: [table('A1:C', { name: 'Sales' })],
        notes: [note('A1', 'x')],
      },
    ]);
    const streamed: CellValue[][] = [];
    for await (const row of streamSheetRows(new Blob([bytes as BlobPart]).stream())) {
      streamed.push(row.cells.map(cell => cell.value));
    }

    expect(streamed).toEqual(rows());
  });
});

describe('Open table ranges', () => {
  it('normalise to the start cell and the last column', () => {
    expect(table('a1:c', { name: 'T' }).table.range).toBe('A1:C');
    expect(table('C3:$A', { name: 'T' }).table.range).toBe('A3:C');
    expect(table('$B$2:B', { name: 'T', totalsRow: { X: 'sum' } }).table.range).toBe('B2:B');
    expect(() => table('A1:3', { name: 'T' })).toThrow('Invalid range format: A1:3');
    expect(() => table('A1:B2:C', { name: 'T' })).toThrow('Invalid range format');
  });

  it('end at the last data row in ExcelWriter, with the totals row below', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      {
        data: rows(),
        tables: [table('A1:C', { name: 'Sales', totalsRow: { Revenue: 'sum' } })],
      },
    ]);
    const [sheet] = parseExcel(bytes, { tables: readTables() }).sheets;

    expect(sheet.tables).toEqual([
      { name: 'Sales', range: 'A1:C5', totalsRow: { Revenue: 'sum' } },
    ]);
    expect(sheet.data[4][2].formula).toBe('SUBTOTAL(109,Sales[Revenue])');
    expect(() =>
      new ExcelWriter().createWorkbookBuffer([
        { data: [['A']], tables: [table('A1:A', { name: 'One' })] },
      ])
    ).toThrow('Table "One" needs at least 2 rows');
  });

  it('are refused by Workbook.addTable', () => {
    const workbook = Workbook.fromBuffer(
      new ExcelWriter().createWorkbookBuffer([{ data: rows() }])
    );

    expect(() => workbook.addTable('Sheet1', 'A1:C', { name: 'Sales' })).toThrow(
      'addTable needs a range with an end row, such as A1:D10, not A1:C'
    );
  });
});
