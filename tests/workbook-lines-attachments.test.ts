import { describe, expect, it } from 'vitest';
import {
  ExcelReader,
  ExcelWriter,
  Workbook,
  image,
  note,
  readImages,
  readNotes,
  readTables,
  table,
} from '../src';

const PIXEL_PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/eL9GtQAAAABJRU5ErkJggg=='
  ),
  char => char.charCodeAt(0)
);

const workbookWithImages = (): Workbook =>
  Workbook.fromBuffer(
    new ExcelWriter().createWorkbookBuffer([
      {
        data: [['a'], ['b'], ['c'], ['d'], ['e'], ['f']],
        images: [image(PIXEL_PNG, 'B3:C4'), image(PIXEL_PNG, 'E2')],
        options: { name: 'Sheet' },
      },
    ])
  );

const imagesAfterSave = (workbook: Workbook) =>
  new ExcelReader({ images: readImages() })
    .parseFromBuffer(workbook.toBuffer())
    .sheets[0].images?.map(({ range, from, to }) => ({
      range,
      from: [from.row, from.col],
      to: to && [to.row, to.col],
    }));

describe('Workbook row and column edits move images', () => {
  it('moves images below an inserted row and grows images that span it', () => {
    const workbook = workbookWithImages();
    workbook.insertRows('Sheet', 3, 2);
    expect(imagesAfterSave(workbook)).toEqual([
      { range: 'B3:C6', from: [2, 1], to: [6, 3] },
      { range: 'E2', from: [1, 4], to: undefined },
    ]);
  });

  it('moves images right of an inserted column', () => {
    const workbook = workbookWithImages();
    workbook.insertColumns('Sheet', 0, 1);
    expect(imagesAfterSave(workbook)?.map(entry => entry.range)).toEqual(['C3:D4', 'F2']);
  });

  it('drops an image whose cells are all deleted and clips one that loses its top', () => {
    const workbook = workbookWithImages();
    workbook.deleteRows('Sheet', 1, 2);
    expect(imagesAfterSave(workbook)).toEqual([{ range: 'B2:C2', from: [1, 1], to: [2, 3] }]);
  });

  it('keeps images in place for edits below them', () => {
    const workbook = workbookWithImages();
    workbook.duplicateRow('Sheet', 5, 3);
    expect(imagesAfterSave(workbook)?.map(entry => entry.range)).toEqual(['B3:C4', 'E2']);
  });
});

const workbookWithNotesAndTable = (): Workbook =>
  Workbook.fromBuffer(
    new ExcelWriter().createWorkbookBuffer([
      {
        data: [
          ['Title'],
          [],
          ['Item', 'Qty', 'Price'],
          ['Laptop', 1, 999],
          ['Mouse', 2, 29],
          ['Cable', 3, 9],
          [],
          ['Footer'],
        ],
        notes: [note('A1', 'Report title'), note('C5', 'Check price'), note('A8', 'Footer note')],
        tables: [table('A3:C6', { name: 'Lines' })],
        options: { name: 'Sheet' },
      },
    ])
  );

const attachmentsAfterSave = (workbook: Workbook) => {
  const sheet = new ExcelReader({ notes: readNotes(), tables: readTables() }).parseFromBuffer(
    workbook.toBuffer()
  ).sheets[0];
  return {
    notes: sheet.notes?.map(entry => `${entry.cell}:${entry.text}`),
    tables: sheet.tables?.map(entry => `${entry.name}:${entry.range}`),
  };
};

describe('Workbook row and column edits move notes and tables', () => {
  it('grows a table when rows are inserted in its body and moves notes below', () => {
    const workbook = workbookWithNotesAndTable();
    workbook.insertRows('Sheet', 4, 2);
    expect(attachmentsAfterSave(workbook)).toEqual({
      notes: ['A1:Report title', 'C7:Check price', 'A10:Footer note'],
      tables: ['Lines:A3:C8'],
    });
  });

  it('moves a whole table when rows are inserted above it', () => {
    const workbook = workbookWithNotesAndTable();
    workbook.insertRows('Sheet', 1, 1);
    expect(attachmentsAfterSave(workbook).tables).toEqual(['Lines:A4:C7']);
  });

  it('shrinks a table and drops notes on deleted body rows', () => {
    const workbook = workbookWithNotesAndTable();
    workbook.deleteRows('Sheet', 4, 1);
    expect(attachmentsAfterSave(workbook)).toEqual({
      notes: ['A1:Report title', 'A7:Footer note'],
      tables: ['Lines:A3:C5'],
    });
  });

  it('drops a table whose rows are all deleted', () => {
    const workbook = workbookWithNotesAndTable();
    workbook.deleteRows('Sheet', 2, 4);
    expect(attachmentsAfterSave(workbook).tables ?? []).toEqual([]);
  });

  it('grows a table when its last body row is duplicated', () => {
    const workbook = workbookWithNotesAndTable();
    workbook.duplicateRow('Sheet', 5, 2);
    expect(attachmentsAfterSave(workbook).tables).toEqual(['Lines:A3:C8']);
  });

  it('refuses edits that cut through a table and leaves the workbook as it was', () => {
    const workbook = workbookWithNotesAndTable();
    const before = workbook.toBuffer();
    expect(() => workbook.deleteRows('Sheet', 2, 1)).toThrow(/table Lines/);
    expect(() => workbook.deleteRows('Sheet', 3, 3)).toThrow(/table Lines/);
    expect(() => workbook.insertColumns('Sheet', 1, 1)).toThrow(/table Lines/);
    expect(() => workbook.deleteColumns('Sheet', 2, 1)).toThrow(/table Lines/);
    expect(attachmentsAfterSave(workbook)).toEqual(
      attachmentsAfterSave(Workbook.fromBuffer(before))
    );
  });

  it('moves a table and notes right when columns are inserted before them', () => {
    const workbook = workbookWithNotesAndTable();
    workbook.insertColumns('Sheet', 0, 1);
    expect(attachmentsAfterSave(workbook)).toEqual({
      notes: ['B1:Report title', 'D5:Check price', 'B8:Footer note'],
      tables: ['Lines:B3:D6'],
    });
  });
});

describe('table totals rows', () => {
  it('refuses to delete the totals row of a table', () => {
    const workbook = Workbook.fromBuffer(
      new ExcelWriter().createWorkbookBuffer([
        {
          data: [
            ['Item', 'Qty'],
            ['a', 1],
            ['b', 2],
            [null, null],
          ],
          tables: [table('A1:B4', { name: 'Totals', totalsRow: { Qty: 'sum' } })],
          options: { name: 'Sheet' },
        },
      ])
    );
    expect(() => workbook.deleteRows('Sheet', 3, 1)).toThrow(/table Totals/);
    expect(() => workbook.deleteRows('Sheet', 1, 2)).toThrow(/table Totals/);
    workbook.deleteRows('Sheet', 1, 1);
    expect(attachmentsAfterSave(workbook).tables).toEqual(['Totals:A1:B3']);
  });
});
