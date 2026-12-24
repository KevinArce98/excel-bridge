import { describe, expect, it } from 'vitest';
import { ALL_PARTS } from './helpers/workbook-parts';
import { strFromU8, unzipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  chart,
  image,
  note,
  parseExcel,
  pivotTable,
  readNotes,
  readPivotTables,
  readThreadedComments,
  sheetProtection,
  table,
  threadedComment,
  workbookProtection,
} from '../src';
import type { ExcelData } from '../src';

const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 2,
  0, 0, 0, 2, 8, 2, 0, 0, 0,
]);

const everyFeature = (): ExcelData[] => [
  {
    data: [
      ['Name', 'Score'],
      [
        {
          richText: [
            { text: 'Ann ', bold: true },
            { text: 'Lee', color: '#C00000' },
          ],
        },
        3,
      ],
      ['Bob', 5],
    ],
    styles: {
      '0-0': { bold: true, strike: true, textRotation: -30 },
      '1-1': { indent: 1, align: 'left', shrinkToFit: true, locked: false },
      '2-1': { hidden: true, border: { diagonal: 'thin', diagonalUp: true } },
    },
    conditionalFormats: [
      { type: 'dataBar', range: 'B2:B3' },
      { type: 'iconSet', range: 'B2:B3', iconSet: '3Arrows' },
    ],
    hyperlinks: [{ range: 'A3', url: 'https://example.com' }],
    images: [image(PNG, 'E2')],
    charts: [chart('G2:L12', { type: 'column', data: 'A1:B3', title: 'Scores' })],
    notes: [note('A2', 'First note'), note('B3', 'Second', { visible: true })],
    tables: [table('A1:B3', { name: 'Scores' })],
    options: { name: 'One', protection: sheetProtection({ password: 'pw' }) },
  },
  {
    data: [['Item', 'Qty'], ['x', 1], []],
    tables: [table('A1:B3', { name: 'Items', totalsRow: { Qty: 'sum' } })],
    notes: [note('D1', 'Other sheet')],
    options: { name: 'Two' },
  },
  {
    data: [['Pivot below']],
    notes: [note('A1', 'Classic note')],
    threadedComments: [
      threadedComment('B1', {
        author: 'Ana',
        text: 'Check the totals',
        date: new Date(Date.UTC(2024, 0, 2)),
        replies: [{ author: 'Ben', text: 'Done', date: new Date(Date.UTC(2024, 0, 3)) }],
        resolved: true,
      }),
    ],
    pivotTables: [
      pivotTable({
        name: 'Scores',
        source: 'Two!A1:B2',
        target: 'A3',
        rows: ['Item'],
        values: [{ field: 'Qty', numberFormat: '0.0' }],
      }),
    ],
    options: { name: 'Three' },
  },
];

const contentTypeFor = (contentTypes: string, path: string): boolean =>
  contentTypes.includes(`PartName="/${path}"`) ||
  contentTypes.includes(`Extension="${path.slice(path.lastIndexOf('.') + 1)}"`);

describe.each([false, true])(
  'a package with every new feature (sharedStrings %s)',
  sharedStrings => {
    const bytes = new ExcelWriter({
      sharedStrings,
      protection: workbookProtection({ password: 'pw' }),
    }).createWorkbookBuffer(everyFeature());
    const files = unzipSync(bytes);
    const text = (path: string) => strFromU8(files[path]);

    it('has only well-formed XML parts', () => {
      for (const path of Object.keys(files).filter(name => !name.startsWith('xl/media/'))) {
        expect(XMLValidator.validate(text(path)), path).toBe(true);
      }
    });

    it('gives every part a content type', () => {
      const contentTypes = text('[Content_Types].xml');
      for (const path of Object.keys(files).filter(name => name !== '[Content_Types].xml')) {
        expect(contentTypeFor(contentTypes, path), path).toBe(true);
      }
    });

    it('points every relationship at a part that exists', () => {
      for (const relsPath of Object.keys(files).filter(name => name.endsWith('.rels'))) {
        const directory = relsPath.replace(/_rels\/[^/]+$/, '');
        for (const [, target, mode] of text(relsPath).matchAll(
          /Target="([^"]+)"(?: TargetMode="(\w+)")?/g
        )) {
          if (mode === 'External') continue;
          const resolved = new URL(target, `file:///${directory}`).pathname.slice(1);
          expect(files[resolved], `${relsPath} -> ${target}`).toBeDefined();
        }
      }
    });

    it('reads back and survives a Workbook round trip', () => {
      const parsed = parseExcel(bytes);
      const again = parseExcel(Workbook.fromBuffer(bytes, ALL_PARTS).toBuffer());
      const withParts = (input: Uint8Array) =>
        parseExcel(input, {
          notes: readNotes(),
          pivotTables: readPivotTables(),
          threadedComments: readThreadedComments(),
        }).sheets[2];

      expect(withParts(Workbook.fromBuffer(bytes, ALL_PARTS).toBuffer())).toEqual(withParts(bytes));

      expect(parsed.sheets.map(sheet => [sheet.notes, sheet.tables, sheet.protection])).toEqual(
        again.sheets.map(sheet => [sheet.notes, sheet.tables, sheet.protection])
      );
      expect(again.protection).toEqual(parsed.protection);
      expect(again.sheets[0].conditionalFormats).toEqual(parsed.sheets[0].conditionalFormats);
      expect(again.sheets[0].styles).toEqual(parsed.sheets[0].styles);
      expect(again.sheets[0].data[1][0]).toEqual(parsed.sheets[0].data[1][0]);
    });
  }
);
