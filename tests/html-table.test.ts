import { afterEach, describe, expect, it, vi } from 'vitest';
import { ExcelReader, ExcelWriter, tableToSheet } from '../src';
import type { HtmlTableCellLike, HtmlTableLike, HtmlTableRowLike } from '../src';

interface FakeCell extends HtmlTableCellLike {
  rowSpan: number;
  colSpan: number;
}

const cell = (
  textContent: string | null,
  { rowSpan = 1, colSpan = 1, tagName = 'TD' } = {}
): FakeCell => ({ textContent, rowSpan, colSpan, tagName });

const th = (text: string, spans: { rowSpan?: number; colSpan?: number } = {}) =>
  cell(text, { ...spans, tagName: 'TH' });

interface FakeRow extends HtmlTableRowLike {
  display: string;
}

const row = (cells: FakeCell[], display = 'table-row'): FakeRow => ({ cells, display });

const table = (...rows: FakeRow[]): HtmlTableLike => ({ rows });

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('tableToSheet', () => {
  it('reads text, turns numeric text into numbers and empty cells into null', () => {
    const sheet = tableToSheet(
      table(
        row([th('Item'), th('Qty'), th('Code')]),
        row([cell('  Apple \n pie '), cell('1,234.5'), cell('00123')]),
        row([cell(''), cell('-7'), cell(null)]),
        row([cell('12abc'), cell('1,23'), cell('1e3')])
      )
    );
    expect(sheet).toEqual({
      data: [
        ['Item', 'Qty', 'Code'],
        ['Apple pie', 1234.5, '00123'],
        [null, -7, null],
        ['12abc', '1,23', '1e3'],
      ],
    });
  });

  it('keeps every cell as text with raw', () => {
    const sheet = tableToSheet(table(row([cell('42'), cell('3.5')])), { raw: true });
    expect(sheet.data).toEqual([['42', '3.5']]);
  });

  it('turns rowspan and colspan into merged ranges and shifts later cells', () => {
    const sheet = tableToSheet(
      table(
        row([th('Region', { rowSpan: 2 }), th('Sales', { colSpan: 2 })]),
        row([th('Q1'), th('Q2')]),
        row([cell('North'), cell('10'), cell('20')])
      )
    );
    expect(sheet.data).toEqual([
      ['Region', 'Sales'],
      [null, 'Q1', 'Q2'],
      ['North', 10, 20],
    ]);
    expect(sheet.mergeCells).toEqual(['A1:A2', 'B1:C1']);
  });

  it('clamps a rowspan that runs past the table and treats rowspan 0 as to the end', () => {
    const sheet = tableToSheet(
      table(row([cell('a', { rowSpan: 0 }), cell('b', { rowSpan: 9 })]), row([]), row([cell('c')]))
    );
    expect(sheet.mergeCells).toEqual(['A1:A3', 'B1:B3']);
    expect(sheet.data[2]).toEqual([null, null, 'c']);
  });

  it('styles th cells with headerStyle', () => {
    const bold = tableToSheet(table(row([th('A'), cell('b')]), row([th('C'), cell('d')])), {
      headerStyle: true,
    });
    expect(bold.styles).toEqual({ '0-0': { bold: true }, '1-0': { bold: true } });

    const custom = tableToSheet(table(row([th('A')])), {
      headerStyle: { bold: true, background: '#EEEEEE' },
    });
    expect(custom.styles).toEqual({ '0-0': { bold: true, background: '#EEEEEE' } });
    expect(tableToSheet(table(row([th('A')]))).styles).toBeUndefined();
  });

  it('sets the sheet name', () => {
    expect(tableToSheet(table(row([cell('a')])), { name: 'Report' }).options).toEqual({
      name: 'Report',
    });
  });

  it('skips rows hidden with display:none when skipHidden is set and shrinks spans over them', () => {
    vi.stubGlobal('getComputedStyle', (element: FakeRow) => ({ display: element.display }));
    const source = table(
      row([cell('a', { rowSpan: 3 }), cell('1')]),
      row([cell('2')], 'none'),
      row([cell('3')])
    );
    expect(tableToSheet(source).data).toEqual([
      ['a', 1],
      [null, 2],
      [null, 3],
    ]);
    const visible = tableToSheet(source, { skipHidden: true });
    expect(visible.data).toEqual([
      ['a', 1],
      [null, 3],
    ]);
    expect(visible.mergeCells).toEqual(['A1:A2']);
  });

  it('ignores skipHidden where getComputedStyle does not exist', () => {
    vi.stubGlobal('getComputedStyle', undefined);
    const sheet = tableToSheet(table(row([cell('a')], 'none')), { skipHidden: true });
    expect(sheet.data).toEqual([['a']]);
  });

  it('produces input the writer accepts', () => {
    const sheet = tableToSheet(table(row([th('A', { colSpan: 2 })]), row([cell('1'), cell('2')])), {
      headerStyle: true,
      name: 'T',
    });
    const parsed = new ExcelReader().parseFromBuffer(
      new ExcelWriter().createWorkbookBuffer([sheet])
    ).sheets[0];
    expect(parsed.name).toBe('T');
    expect(parsed.mergeCells).toEqual(['A1:B1']);
    expect(parsed.data[1].map(entry => entry.value)).toEqual([1, 2]);
  });
});

describe('tableToSheet with hidden spanning rows', () => {
  it('does not let a hidden row reserve cells in the rows below it', () => {
    vi.stubGlobal('getComputedStyle', (element: FakeRow) => ({ display: element.display }));
    const source = table(
      row([cell('hidden', { rowSpan: 2 })], 'none'),
      row([cell('a'), cell('b')])
    );

    const sheet = tableToSheet(source, { skipHidden: true });
    expect(sheet.data).toEqual([['a', 'b']]);
    expect(sheet.mergeCells).toBeUndefined();
  });
});
