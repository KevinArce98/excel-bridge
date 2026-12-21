import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  image,
  note,
  parseExcel,
  sheetProtection,
  table,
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
      const again = parseExcel(Workbook.fromBuffer(bytes).toBuffer());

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
