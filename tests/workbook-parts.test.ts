import { describe, expect, it } from 'vitest';
import {
  ExcelReader,
  ExcelWriter,
  Workbook,
  dataBar,
  iconSet,
  parseExcel,
  readCharts,
  readFormatExtensions,
  readPivotTables,
  readThreadedComments,
  threadedComment,
  workbookCharts,
  workbookFormatExtensions,
  workbookPivotTables,
  workbookThreadedComments,
  workbookUnknownParts,
} from '../src';
import type { PivotTableOptions, WorkbookParts } from '../src';
import { fixture } from './helpers/read';
import { expectWellFormedPackage, text } from './helpers/package-parts';
import type { Files } from './helpers/package-parts';

const unmodeled = () => fixture('hucre-unmodeled.xlsx');

const paths = (files: Files, pattern: RegExp): string[] =>
  [...files.keys()].filter(path => pattern.test(path)).sort();

const save = (bytes: Uint8Array, parts?: WorkbookParts, edit?: (book: Workbook) => void) => {
  const book = Workbook.fromBuffer(bytes, parts);
  edit?.(book);
  return expectWellFormedPackage(book.toBuffer());
};

const extras = (): Uint8Array =>
  new ExcelWriter().createWorkbookBuffer([
    {
      data: [
        ['Item', 'Sales'],
        ['a', 1],
        ['b', 2],
      ],
      threadedComments: [threadedComment('A1', { author: 'Ana', text: 'Check the totals' })],
      conditionalFormats: [
        dataBar('B2:B3', { direction: 'rightToLeft' }),
        iconSet('B2:B3', { iconSet: '3Stars' }),
      ],
      options: { name: 'Sales' },
    },
  ]);

const totals: PivotTableOptions = {
  name: 'Totals',
  source: 'Data!A1:B3',
  target: 'A1',
  rows: ['Item'],
  values: [{ field: 'Sales' }],
};

const formatsOf = (bytes: Uint8Array) =>
  new ExcelReader({ formatExtensions: readFormatExtensions() }).parseFromBuffer(bytes).sheets[0]
    .conditionalFormats ?? [];

describe('a Workbook without optional parts', () => {
  it('drops charts, pivot tables and the parts it does not model, and keeps pictures', () => {
    const book = Workbook.fromBuffer(unmodeled());
    const files = expectWellFormedPackage(book.toBuffer());

    expect(paths(files, /theme|charts\/|pivot/)).toEqual([]);
    expect(paths(files, /^xl\/media\//)).toEqual(['xl/media/image1.png']);
    expect(text(files, 'xl/drawings/drawing1.xml')).not.toContain('c:chart');
    expect(text(files, 'xl/worksheets/sheet1.xml')).not.toContain('extLst');
    expect(book.getPivotTables('Pivot')).toEqual([]);
    expect(book.hasMacros).toBe(false);
    expect(parseExcel(book.toBuffer()).sheets.map(sheet => sheet.name)).toEqual(['Data', 'Pivot']);
  });

  it('drops threaded comments and keeps data bars and icon sets without Excel 2010 options', () => {
    const book = Workbook.fromBuffer(extras());
    const bytes = book.toBuffer();
    const files = expectWellFormedPackage(bytes);

    expect(book.getThreadedComments('Sales')).toEqual([]);
    expect(book.getNotes('Sales')).toEqual([]);
    expect(paths(files, /threaded|person/i)).toEqual([]);
    expect(formatsOf(bytes)).toEqual([{ type: 'dataBar', range: 'B2:B3', color: '#638EC6' }]);
  });

  it('still edits rows and columns of a file with charts and pivot tables', () => {
    const files = save(unmodeled(), undefined, book => {
      book.insertRows('Data', 0, 2);
      book.deleteColumns('Data', 0);
      book.renameSheet('Data', 'Source');
      book.removeThreadedComment('Source', 'A1');
      book.removePivotTable('Pivot', 'Missing');
    });
    expect(text(files, 'xl/workbook.xml')).toContain('name="Source"');
  });

  it('throws a clear error from the methods that add what a part models', () => {
    const book = Workbook.create();
    book.addSheet('Data', [
      ['Item', 'Sales'],
      ['a', 1],
    ]);
    book.addSheet('Report');

    expect(() => book.addPivotTable('Report', totals)).toThrow(
      'addPivotTable needs the pivot tables part: load or create the workbook with { pivotTables: workbookPivotTables() }'
    );
    expect(() => book.setThreadedComment('Data', 'A1', { author: 'Ana', text: 'Hi' })).toThrow(
      'setThreadedComment needs the threaded comments part: load or create the workbook with { threadedComments: workbookThreadedComments() }'
    );
  });

  it('writes an Excel 2010 data bar made with dataBar(), and refuses one without it', () => {
    const book = Workbook.create();
    book.addSheet('Data', [[1], [2]]);
    book.addConditionalFormat('Data', dataBar('A1:A2', { direction: 'rightToLeft' }));
    expect(formatsOf(book.toBuffer())).toMatchObject([
      { type: 'dataBar', direction: 'rightToLeft' },
    ]);

    const plain = Workbook.create();
    plain.addSheet('Data', [[1], [2]]);
    plain.addConditionalFormat('Data', {
      type: 'dataBar',
      range: 'A1:A2',
      direction: 'rightToLeft',
    });
    expect(() => plain.toBuffer()).toThrow('Write the Excel 2010 options at A1:A2 with dataBar()');
  });

  it('refuses a part made by another helper', () => {
    expect(() => Workbook.create({ charts: readCharts() as never })).toThrow(
      'Create charts with workbookCharts() from excel-bridge'
    );
    expect(() =>
      Workbook.fromBuffer(extras(), { pivotTables: readPivotTables() as never })
    ).toThrow('Create pivotTables with workbookPivotTables() from excel-bridge');
    expect(() =>
      Workbook.fromBuffer(extras(), { threadedComments: readThreadedComments() as never })
    ).toThrow('Create threadedComments with workbookThreadedComments() from excel-bridge');
    expect(() => Workbook.create({ unknownParts: {} as never })).toThrow(
      'Create unknownParts with workbookUnknownParts() from excel-bridge'
    );
  });
});

describe('each optional part on its own', () => {
  it('keeps the charts with workbookCharts()', () => {
    const files = save(unmodeled(), { charts: workbookCharts() });
    expect(paths(files, /^xl\/charts\/chart\d+\.xml$/)).toHaveLength(1);
    expect(paths(files, /theme|pivot/)).toEqual([]);
  });

  it('keeps the pivot tables with workbookPivotTables()', () => {
    const book = Workbook.fromBuffer(unmodeled(), { pivotTables: workbookPivotTables() });
    const files = expectWellFormedPackage(book.toBuffer());
    expect(book.getPivotTables('Pivot')).toHaveLength(1);
    expect(paths(files, /^xl\/pivotTables\/pivotTable\d+\.xml$/)).toHaveLength(1);
    expect(paths(files, /theme|charts\//)).toEqual([]);
  });

  it('keeps the threaded comments with workbookThreadedComments()', () => {
    const book = Workbook.fromBuffer(extras(), { threadedComments: workbookThreadedComments() });
    expect(book.getThreadedComments('Sales')).toMatchObject([
      { cell: 'A1', author: 'Ana', text: 'Check the totals' },
    ]);
    book.setThreadedComment('Sales', 'B2', { author: 'Ben', text: 'Fine' });
    const again = new ExcelReader({ threadedComments: readThreadedComments() }).parseFromBuffer(
      book.toBuffer()
    );
    expect(again.sheets[0].threadedComments?.map(entry => entry.cell)).toEqual(['A1', 'B2']);
  });

  it('keeps the Excel 2010 options with workbookFormatExtensions()', () => {
    const bytes = Workbook.fromBuffer(extras(), {
      formatExtensions: workbookFormatExtensions(),
    }).toBuffer();
    expect(formatsOf(bytes)).toMatchObject([
      { type: 'dataBar', direction: 'rightToLeft' },
      { type: 'iconSet', iconSet: '3Stars' },
    ]);
  });

  it('keeps the theme, the drawing with its chart and the pivot table as they were with workbookUnknownParts()', () => {
    const book = Workbook.fromBuffer(unmodeled(), { unknownParts: workbookUnknownParts() });
    const files = expectWellFormedPackage(book.toBuffer());
    expect(paths(files, /theme/)).toEqual(['xl/theme/theme1.xml']);
    expect(text(files, 'xl/drawings/drawing1.xml')).toContain('c:chart');
    expect(text(files, 'xl/drawings/drawing1.xml')).toContain('TextBox 1');
    expect(paths(files, /^xl\/pivotTables\/pivotTable\d+\.xml$/)).toHaveLength(1);
    expect(book.getPivotTables('Pivot')).toEqual([]);
  });

  it('keeps the Excel 2010 rules as they were with workbookUnknownParts() alone', () => {
    const bytes = Workbook.fromBuffer(extras(), {
      unknownParts: workbookUnknownParts(),
    }).toBuffer();
    expect(formatsOf(bytes)).toEqual([
      { type: 'dataBar', range: 'B2:B3', color: '#638EC6' },
      expect.objectContaining({ type: 'iconSet', iconSet: '3Stars' }),
    ]);
  });

  it('adds a pivot table to a workbook made with create(parts)', () => {
    const book = Workbook.create({ pivotTables: workbookPivotTables() });
    book.addSheet('Data', [
      ['Item', 'Sales'],
      ['a', 1],
      ['b', 2],
    ]);
    book.addSheet('Report');
    book.addPivotTable('Report', totals);
    const parsed = new ExcelReader({ pivotTables: readPivotTables() }).parseFromBuffer(
      book.toBuffer()
    );
    expect(parsed.sheets[1].pivotTables).toMatchObject([
      { name: 'Totals', source: "'Data'!A1:B3" },
    ]);
  });
});
