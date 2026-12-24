import { describe, expect, it } from 'vitest';
import { unzipSync } from 'fflate';
import { ExcelWriter, Workbook, parseExcel } from '../src';
import type { PackageParts } from '../src';
import { part } from './helpers/read';

describe('transform', () => {
  it('receives every part before zipping and can change, add and remove parts', () => {
    let seen: string[] = [];
    const bytes = new ExcelWriter({
      transform: (parts: PackageParts) => {
        seen = [...parts.keys()];
        const sheet = parts.get('xl/worksheets/sheet1.xml') as string;
        parts.set(
          'xl/worksheets/sheet1.xml',
          sheet.replace('</sheetData>', '</sheetData>\n  <sheetCalcPr fullCalcOnLoad="1"/>')
        );
        parts.set('customXml/item1.xml', '<root/>');
        parts.set('xl/media/raw.bin', new Uint8Array([1, 2, 3]));
        parts.delete('docProps/app.xml');
      },
    }).createWorkbookBuffer([{ data: [['a']] }]);
    const files = unzipSync(bytes);

    expect(seen).toEqual(
      expect.arrayContaining([
        '[Content_Types].xml',
        '_rels/.rels',
        'xl/workbook.xml',
        'xl/styles.xml',
        'xl/worksheets/sheet1.xml',
        'docProps/core.xml',
        'docProps/app.xml',
      ])
    );
    expect(part(bytes, 'xl/worksheets/sheet1.xml')).toContain('<sheetCalcPr fullCalcOnLoad="1"/>');
    expect(part(bytes, 'customXml/item1.xml')).toBe('<root/>');
    expect([...files['xl/media/raw.bin']]).toEqual([1, 2, 3]);
    expect(files['docProps/app.xml']).toBeUndefined();
    expect(parseExcel(bytes).sheets[0].data[0][0].value).toBe('a');
  });

  it('also applies to createWorkbook and to Workbook.toBuffer', async () => {
    const transform = (parts: PackageParts) => parts.set('extra.txt', 'x');
    const blob = new ExcelWriter({ transform }).createWorkbook([{ data: [['a']] }]);
    const workbook = Workbook.create();
    workbook.addSheet('S', [['a']]);

    expect(part(new Uint8Array(await blob.arrayBuffer()), 'extra.txt')).toBe('x');
    expect(part(workbook.toBuffer({ transform }), 'extra.txt')).toBe('x');
  });

  it('rejects a part that is neither text nor bytes', () => {
    expect(() =>
      new ExcelWriter({
        transform: parts => parts.set('bad.xml', 42 as unknown as string),
      }).createWorkbookBuffer([{ data: [] }])
    ).toThrow('transform left part "bad.xml" as neither a string nor a Uint8Array');
  });

  it('passes errors from the callback through', () => {
    expect(() =>
      new ExcelWriter({
        transform: () => {
          throw new Error('boom');
        },
      }).createWorkbookBuffer([{ data: [] }])
    ).toThrow('boom');
  });
});
