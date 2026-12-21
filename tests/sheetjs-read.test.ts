import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import * as XLSX from '@e965/xlsx';
import * as EB from '../src/sheetjs';
import { ExcelWriter, definedNames, hyperlink } from '../src';
import type { ParsingOptions } from '../src/sheetjs';
import { canonical, withTimeZone } from './helpers/sheetjs';

const zone = withTimeZone('America/New_York');
beforeAll(zone.set);
afterAll(zone.restore);

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`./fixtures/${name}.xlsx`, import.meta.url)));

const FIXTURES = [
  'exceljs-report',
  'exceljs-text',
  'sheetjs-report',
  'sheetjs-text',
  'hucre-report',
];

const generated = (): Uint8Array =>
  new ExcelWriter({ creator: 'Ada', title: 'Report', subject: 'Q1' }).createWorkbookBuffer([
    {
      data: [
        ['Name', 'Qty', 'When', 'Flag', 'Err', 'F', 'Pct', '', 'Name'],
        [
          'a',
          1.5,
          new Date(2024, 0, 15),
          true,
          { error: '#N/A' },
          { formula: 'B2*2', result: 3 },
          0.25,
          'x',
          'dup',
        ],
        [
          null,
          1234567.891,
          new Date(2024, 0, 15, 13, 45),
          false,
          { error: '#DIV/0!' },
          { formula: 'B3*2' },
          0.5,
        ],
        [],
        [
          'tail',
          -42,
          new Date(1900, 1, 27),
          { text: '=not a formula' },
          { error: '#NULL!' },
          { formula: 'TRUE', result: true },
          -0.125,
          'line\nbreak',
        ],
        [null, 0.1 + 0.2, null, null, null, { formula: '"s"', result: 's' }, 1e21],
      ],
      styles: {
        '1-6': { numberFormat: '0.00%' },
        '2-6': { numberFormat: '0%' },
        '2-1': { numberFormat: '#,##0.00' },
        '2-2': { numberFormat: 'yyyy-mm-dd hh:mm' },
        '4-1': { numberFormat: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)' },
        '4-6': { numberFormat: '# ?/8' },
        '5-1': { numberFormat: '0.000' },
        '5-6': { numberFormat: '0.00E+00' },
        '5-2': { numberFormat: 'yyyy', bold: true },
      },
      mergeCells: ['A7:B8'],
      hyperlinks: [
        hyperlink.url('A2', 'https://example.com', { tooltip: 'Go' }),
        hyperlink.internal('A5', 'Other!B2'),
      ],
      options: {
        name: 'Data',
        columnWidths: [10, 20, undefined as unknown as number, 12],
        rowHeights: { 0: 30 },
        hiddenRows: [3],
        hiddenColumns: [4],
        autoFilter: { range: 'A1:C3' },
        rowOutlineLevels: { 2: 1 },
        columnOutlineLevels: { 5: 2 },
      },
    },
    { data: [['hidden']], options: { name: 'Other', state: 'hidden' } },
    { data: [['very']], options: { name: 'Secret', state: 'veryHidden' } },
  ]);

const writtenBySheetJs = (): Uint8Array => {
  const worksheet = XLSX.utils.aoa_to_sheet([
    ['Item', 'Price', 'Date', 'Ok'],
    ['tea', 2.5, new Date(2024, 5, 30, 8, 15), true],
    ['cake', -1234.5, new Date(2023, 11, 31), false],
    [null, { t: 'n', v: 7, f: 'B2+B3', z: '0.0' }, null, { t: 'e', v: 0x2a }],
  ]);
  worksheet['B2'].z = '#,##0.00';
  worksheet['!merges'] = [XLSX.utils.decode_range('A5:B6')];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Prices');
  return XLSX.write(workbook, { type: 'array', bookType: 'xlsx' }) as Uint8Array;
};

const READ_OPTIONS: ParsingOptions[] = [
  {},
  { cellDates: true },
  { cellNF: true },
  { cellFormula: false },
  { cellText: false },
  { cellHTML: false },
  { sheetStubs: true },
  { sheetRows: 2 },
  { cellDates: true, dateNF: 'yyyy-mm-dd' },
];

const JSON_OPTIONS = [
  {},
  { header: 1 as const },
  { header: 'A' as const },
  { header: ['a', 'b', 'c'] },
  { raw: false },
  { rawNumbers: false },
  { raw: false, rawNumbers: true },
  { defval: '' },
  { defval: null, blankrows: true },
  { range: 1 },
  { range: 'B1:D4' },
  { header: 1 as const, blankrows: false },
  { raw: false, dateNF: 'yyyy-mm-dd' },
  { UTC: true },
  { skipHidden: true },
];

const CSV_OPTIONS = [
  {},
  { FS: ';', RS: '\r\n' },
  { blankrows: false },
  { strip: true },
  { forceQuotes: true },
  { rawNumbers: true },
  { skipHidden: true },
  { dateNF: 'yyyy-mm-dd' },
];

const sources: Array<[string, () => Uint8Array]> = [
  ...FIXTURES.map((name): [string, () => Uint8Array] => [name, () => fixture(name)]),
  ['excel-bridge workbook', generated],
  ['SheetJS workbook', writtenBySheetJs],
];

type LooseSheet = Record<string, unknown>;

const comparable = (name: string, sheet: LooseSheet, other: LooseSheet): LooseSheet => {
  const copy: LooseSheet = {};
  for (const [key, value] of Object.entries(sheet)) {
    if (key === '!fullref' && !('!fullref' in other)) continue;
    if (key.startsWith('!') || !value || typeof value !== 'object') {
      copy[key] = value;
      continue;
    }
    const cell = { ...(value as Record<string, unknown>) };
    if (cell.t === 'z' && cell.f === undefined && cell.l === undefined) continue;
    if (cell.l) {
      const link = cell.l as { Target: string; Tooltip?: string };
      cell.l = { Target: link.Target, ...(link.Tooltip ? { Tooltip: link.Tooltip } : {}) };
    }
    if (name === 'exceljs-text' && key === 'A1') delete cell.h;
    copy[key] = cell;
  }
  return copy;
};

describe.each(sources)('read %s like SheetJS 0.20.3', (name, bytes) => {
  it.each(READ_OPTIONS)('builds the same cells with %j', options => {
    const expected = XLSX.read(bytes(), { ...options });
    const actual = EB.read(bytes(), { ...options });

    expect(actual.SheetNames).toEqual(expected.SheetNames);
    expect(actual.Workbook?.Sheets?.map(sheet => sheet.Hidden)).toEqual(
      expected.Workbook?.Sheets?.map(sheet => sheet.Hidden)
    );
    for (const sheetName of expected.SheetNames) {
      const want = expected.Sheets[sheetName];
      const got = actual.Sheets[sheetName];
      expect(canonical(comparable(name, got, want))).toEqual(
        canonical(comparable(name, want, got))
      );
    }
  });

  it('gives the same sheet_to_json, sheet_to_csv, sheet_to_html and sheet_to_formulae', () => {
    for (const options of [{}, { cellDates: true }, { cellStyles: true }]) {
      const expected = XLSX.read(bytes(), options);
      const actual = EB.read(bytes(), options);
      for (const sheetName of expected.SheetNames) {
        const want = expected.Sheets[sheetName];
        const got = actual.Sheets[sheetName];
        for (const jsonOptions of JSON_OPTIONS) {
          expect(canonical(EB.utils.sheet_to_json(got, { ...jsonOptions }))).toEqual(
            canonical(XLSX.utils.sheet_to_json(want, { ...jsonOptions }))
          );
        }
        for (const csvOptions of CSV_OPTIONS) {
          expect(EB.utils.sheet_to_csv(got, { ...csvOptions })).toBe(
            XLSX.utils.sheet_to_csv(want, { ...csvOptions })
          );
        }
        expect(EB.utils.sheet_to_txt(got)).toBe(XLSX.utils.sheet_to_txt(want));
        expect(EB.utils.sheet_to_formulae(got)).toEqual(XLSX.utils.sheet_to_formulae(want));
        if (name !== 'exceljs-text' && !(name === 'excel-bridge workbook' && options.cellStyles)) {
          expect(EB.utils.sheet_to_html(got)).toBe(XLSX.utils.sheet_to_html(want));
        }
      }
    }
  });
});

describe('read options that shape the workbook', () => {
  it('reads only the sheets asked for and keeps every name', () => {
    for (const sheets of ['Other', 1, ['Data', 2], 'Missing'] as const) {
      const expected = XLSX.read(generated(), { sheets: sheets as string });
      const actual = EB.read(generated(), { sheets: sheets as string });
      expect(actual.SheetNames).toEqual(expected.SheetNames);
      expect(Object.keys(actual.Sheets).sort()).toEqual(Object.keys(expected.Sheets).sort());
    }
  });

  it('returns only names with bookSheets and only properties with bookProps', () => {
    expect(EB.read(generated(), { bookSheets: true })).toEqual({
      SheetNames: ['Data', 'Other', 'Secret'],
    });
    const { Props } = EB.read(generated(), { bookProps: true });
    expect(Props).toMatchObject({ Author: 'Ada', Title: 'Report', Subject: 'Q1' });
    expect(Props?.CreatedDate).toBeInstanceOf(Date);
    expect(Object.keys(EB.read(generated(), { bookProps: true }))).toEqual(['Props']);
  });

  it('reads properties, hidden sheets, defined names and the bookType', () => {
    const workbook = EB.read(
      new ExcelWriter({
        creator: 'Ada',
        definedNames: definedNames([
          { name: 'Total', refersTo: 'One!$A$1' },
          { name: 'Local', refersTo: 'Two!$A$1', sheet: 'Two', hidden: true },
        ]),
      }).createWorkbookBuffer([
        { data: [[1]], options: { name: 'One' } },
        { data: [[2]], options: { name: 'Two' } },
      ])
    );
    expect(workbook.bookType).toBe('xlsx');
    expect(workbook.Props?.Author).toBe('Ada');
    expect(workbook.Workbook?.Names).toEqual([
      { Name: 'Total', Ref: 'One!$A$1' },
      { Name: 'Local', Ref: 'Two!$A$1', Sheet: 1, Hidden: true },
    ]);
  });

  it('reads column widths and row heights with cellStyles, as SheetJS does', () => {
    const expected = XLSX.read(generated(), { cellStyles: true }).Sheets.Data;
    const actual = EB.read(generated(), { cellStyles: true }).Sheets.Data;
    const pick = (columns: unknown[], keys: string[]) =>
      columns.map(column =>
        column
          ? Object.fromEntries(
              Object.entries(column as Record<string, unknown>).filter(([key]) =>
                keys.includes(key)
              )
            )
          : column
      );
    expect(pick(actual['!cols'] ?? [], ['hidden', 'level'])).toEqual(
      pick(expected['!cols'] ?? [], ['hidden', 'level'])
    );
    expect(pick((actual['!cols'] ?? []).slice(0, 5), ['wpx', 'wch', 'width'])).toEqual(
      pick((expected['!cols'] ?? []).slice(0, 5), ['wpx', 'wch', 'width'])
    );
    expect(canonical(actual['!rows'])).toEqual(canonical(expected['!rows']));
  });

  it('keeps the _xlfn prefix only when asked', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      { data: [[{ formula: '_xlfn.CONCAT("a","b")', result: 'ab' }]] },
    ]);
    expect(EB.read(bytes).Sheets.Sheet1.A1.f).toBe('CONCAT("a","b")');
    expect(EB.read(bytes, { xlfn: true }).Sheets.Sheet1.A1.f).toBe('_xlfn.CONCAT("a","b")');
    expect(XLSX.read(bytes).Sheets.Sheet1.A1.f).toBe('CONCAT("a","b")');
  });

  it('passes reader limits through', () => {
    expect(() => EB.read(generated(), { maxCells: 2 })).toThrow(
      expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxCells' })
    );
  });

  it('converts a ParsedWorkbook from any parser', () => {
    const workbook = EB.parsedToSheetJs({
      sheets: [
        {
          name: 'Plugged',
          validations: [],
          data: [
            [
              { coordinate: 'A1', rowIndex: 0, columnIndex: 0, type: 'string', value: 'x' },
              { coordinate: 'B1', rowIndex: 0, columnIndex: 1, type: 'error', value: '#WHAT?' },
            ],
          ],
        },
      ],
      metadata: {},
    });
    expect(workbook.Sheets.Plugged).toEqual({
      '!ref': 'A1:B1',
      A1: { t: 's', v: 'x', h: 'x', w: 'x' },
      B1: { t: 'e', v: undefined, w: '#WHAT?' },
    });
    expect(workbook.Props).toEqual({});
  });
});
