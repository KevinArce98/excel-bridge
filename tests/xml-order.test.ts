import { describe, it, expect } from 'vitest';
import {
  ExcelWriter,
  dataValidation,
  createExcelWorkbookStream,
  image,
  note,
  sheetProtection,
  streamToBuffer,
  table,
  workbookProtection,
} from '../src';
import type { ConditionalFormat } from '../src';
import { unzipSync, strFromU8 } from 'fflate';

const parts = (buffer: Uint8Array) => {
  const files = unzipSync(buffer);
  return {
    workbook: strFromU8(files['xl/workbook.xml']),
    sheet1: strFromU8(files['xl/worksheets/sheet1.xml']),
  };
};

const expectOrdered = (xml: string, markers: string[]) => {
  const positions = markers.map(marker => xml.indexOf(marker));
  markers.forEach((marker, index) => expect(positions[index], marker).toBeGreaterThan(-1));
  expect(positions).toEqual([...positions].sort((a, b) => a - b));
};

const everySection = {
  data: [
    ['A', 'B'],
    ['C', 'D'],
  ],
  mergeCells: ['A2:B2'],
  conditionalFormats: [
    { type: 'colorScale', range: 'A1:A2', colors: ['#F8696B', '#63BE7B'] },
  ] as ConditionalFormat[],
  validations: [dataValidation.list('B2:B2', ['x', 'y'])],
  hyperlinks: [{ range: 'B1', url: 'https://example.com' }],
  options: { freezePane: { row: 1 }, columnWidths: [10, 12], autoFilter: { range: 'A1:B2' } },
};

describe('OOXML element ordering (Excel schema compliance)', () => {
  it('workbook.xml places <sheets> before <calcPr>', () => {
    const { workbook } = parts(new ExcelWriter().createWorkbookBuffer([{ data: [['A']] }]));
    expect(workbook.indexOf('<sheets>')).toBeGreaterThan(-1);
    expect(workbook.indexOf('<calcPr')).toBeGreaterThan(-1);
    expect(workbook.indexOf('<sheets>')).toBeLessThan(workbook.indexOf('<calcPr'));
  });

  it('worksheet orders mergeCells → conditionalFormatting → dataValidations', () => {
    const conditionalFormats: ConditionalFormat[] = [
      { type: 'colorScale', range: 'A1:A2', colors: ['#F8696B', '#63BE7B'] },
    ];
    const buffer = new ExcelWriter().createWorkbookBuffer([
      {
        data: [
          ['A', 'B'],
          ['C', 'D'],
        ],
        mergeCells: ['A1:B1'],
        conditionalFormats,
        validations: [dataValidation.list('A2:A2', ['x', 'y'])],
      },
    ]);
    const { sheet1 } = parts(buffer);

    const merge = sheet1.indexOf('<mergeCells');
    const cf = sheet1.indexOf('<conditionalFormatting');
    const validation = sheet1.indexOf('<dataValidations');

    expect(merge).toBeGreaterThan(-1);
    expect(cf).toBeGreaterThan(-1);
    expect(validation).toBeGreaterThan(-1);
    expect(merge).toBeLessThan(cf);
    expect(cf).toBeLessThan(validation);
  });

  it('worksheet orders every section per the schema', () => {
    const { sheet1 } = parts(new ExcelWriter().createWorkbookBuffer([everySection]));

    expectOrdered(sheet1, [
      '<sheetViews',
      '<cols',
      '<sheetData',
      '</sheetData>',
      '<autoFilter',
      '<mergeCells',
      '<conditionalFormatting',
      '<dataValidations',
      '<hyperlinks',
      '</worksheet>',
    ]);
  });

  it('workbook places definedNames between sheets and calcPr', () => {
    const { workbook } = parts(new ExcelWriter().createWorkbookBuffer([everySection]));

    expectOrdered(workbook, ['</sheets>', '<definedNames>', '<calcPr']);
  });

  it('streaming worksheet follows the same order', async () => {
    const { data, mergeCells, hyperlinks, options } = everySection;
    const buffer = await streamToBuffer(
      createExcelWorkbookStream([{ rows: data, mergeCells, hyperlinks, ...options }])
    );

    expectOrdered(parts(buffer).sheet1, [
      '<sheetViews',
      '<cols',
      '<sheetData',
      '</sheetData>',
      '<autoFilter',
      '<mergeCells',
      '<hyperlinks',
      '</worksheet>',
    ]);
  });

  it('worksheet places sheetProtection after sheetData and the drawings and tables last', () => {
    const png = Uint8Array.from([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0,
      1, 0, 0, 0, 1, 8, 2, 0, 0, 0,
    ]);
    const buffer = new ExcelWriter({ protection: workbookProtection() }).createWorkbookBuffer([
      {
        ...everySection,
        data: [['A', 'B', 'C'], ['C', 'D', 1], [], ['X', 'Y'], [1, 2]],
        options: {
          ...everySection.options,
          pageSetup: undefined,
          protection: sheetProtection({ password: 'x' }),
        },
        images: [image(png, 'H1')],
        notes: [note('A1', 'n')],
        tables: [table('A4:B5', { name: 'T' })],
      },
    ]);
    const { sheet1, workbook } = parts(buffer);

    expectOrdered(sheet1, [
      '</sheetData>',
      '<sheetProtection',
      '<autoFilter',
      '<mergeCells',
      '<conditionalFormatting',
      '<dataValidations',
      '<hyperlinks',
      '<drawing',
      '<legacyDrawing',
      '<tableParts',
      '</worksheet>',
    ]);
    expectOrdered(workbook, ['<workbookPr', '<workbookProtection', '<bookViews']);
  });

  it('keeps sheetData before trailing sections', () => {
    const buffer = new ExcelWriter().createWorkbookBuffer([
      { data: [['A']], mergeCells: ['A1:A1'] },
    ]);
    const { sheet1 } = parts(buffer);
    expect(sheet1.indexOf('</sheetData>')).toBeLessThan(sheet1.indexOf('<mergeCells'));
  });
});
