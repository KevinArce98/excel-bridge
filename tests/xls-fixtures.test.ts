import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  dateToExcelSerial,
  detectSpreadsheetFormat,
  parseExcel,
  parseXls,
  parseXlsFromFile,
} from '../src';
import type { ParsedCell, ParsedWorkbook } from '../src';
import { fixture } from './helpers/read';

type SheetjsCell = [address: string, type: string, value: string | number | boolean];

interface SheetjsReading {
  date1904: boolean;
  sheets: Array<{ name: string; hidden: number; cells: SheetjsCell[] }>;
}

const readings: Record<string, SheetjsReading> = JSON.parse(
  readFileSync(new URL('./fixtures/sheetjs-xls-readings.json', import.meta.url), 'utf8')
);

const DAYS_BETWEEN_DATE_SYSTEMS = 1462;

const asSheetjs = (cell: ParsedCell, date1904: boolean): [string, unknown] => {
  switch (cell.type) {
    case 'string':
      return ['s', cell.value];
    case 'boolean':
      return ['b', cell.value];
    case 'error':
      return ['e', cell.value];
    case 'date':
      return ['n', dateToExcelSerial(cell.value) - (date1904 ? DAYS_BETWEEN_DATE_SYSTEMS : 0)];
    default:
      return ['n', cell.value];
  }
};

const valueCells = (workbook: ParsedWorkbook, sheetIndex: number) =>
  Object.fromEntries(
    workbook.sheets[sheetIndex].data
      .flat()
      .filter(cell => cell.type !== 'empty')
      .map(cell => [cell.coordinate, cell])
  );

const visibleState = (hidden: number) =>
  hidden === 1 ? 'hidden' : hidden === 2 ? 'veryHidden' : undefined;

describe.each(Object.keys(readings))('%s against SheetJS 0.20.3', file => {
  const reading = readings[file];
  const workbook = parseXls(fixture(file));

  it('lists the same sheets with the same visibility', () => {
    expect(workbook.sheets.map(sheet => [sheet.name, sheet.state])).toEqual(
      reading.sheets.map(sheet => [sheet.name, visibleState(sheet.hidden)])
    );
  });

  it('reads exactly the cells SheetJS reads, with the same types and values', () => {
    reading.sheets.forEach((sheetReading, index) => {
      const cells = valueCells(workbook, index);
      expect(Object.keys(cells).sort()).toEqual(
        sheetReading.cells.map(([address]) => address).sort()
      );
      for (const [address, type, value] of sheetReading.cells) {
        const [ourType, ourValue] = asSheetjs(cells[address], reading.date1904);
        expect(ourType, address).toBe(type);
        if (cells[address].type === 'date') expect(ourValue).toBeCloseTo(value as number, 6);
        else expect(ourValue, address).toBe(value);
      }
    });
  });
});

const comparable = (workbook: ParsedWorkbook) =>
  workbook.sheets.map(sheet => ({
    name: sheet.name,
    state: sheet.state,
    rows: sheet.data.map(row =>
      row.map(({ coordinate, type, value }) => ({ coordinate, type, value }))
    ),
    mergeCells: sheet.mergeCells,
    freezePane: sheet.freezePane,
    columnWidths: sheet.columnWidths,
    hiddenColumns: sheet.hiddenColumns,
    numberFormats: Object.fromEntries(
      Object.entries(sheet.styles ?? {}).map(([key, style]) => [key, style.numberFormat])
    ),
  }));

describe.each(['sheetjs-values', 'sheetjs-1904'])(
  '%s.xls against the same workbook as .xlsx',
  name => {
    const fromXls = parseXls(fixture(`${name}.xls`));
    const fromXlsx = parseExcel(fixture(`${name}.xlsx`));

    it('reads the same cells, layout and number formats as parseExcel', () => {
      expect(comparable(fromXls)).toEqual(comparable(fromXlsx));
    });

    it('returns the ParsedWorkbook shape with empty validations and metadata', () => {
      expect(fromXls.metadata).toEqual({});
      expect(fromXls.definedNames).toBeUndefined();
      fromXls.sheets.forEach(sheet => expect(sheet.validations).toEqual([]));
    });
  }
);

describe('sheetjs-values.xls', () => {
  const workbook = parseXls(fixture('sheetjs-values.xls'));
  const [values, strings] = workbook.sheets;
  const at = (coordinate: string) =>
    values.data.flat().find(cell => cell.coordinate === coordinate);

  it('reads dates as local calendar values and keeps their formats', () => {
    expect(at('B17')).toMatchObject({ type: 'date', value: new Date(2024, 1, 29) });
    expect(at('B18')).toMatchObject({ type: 'date', value: new Date(2024, 2, 1, 13, 45, 30) });
    expect(at('B20')).toMatchObject({ type: 'date', value: new Date(2001, 0, 1) });
    expect(values.styles?.['16-1']).toEqual({ numberFormat: 'yyyy-mm-dd' });
    expect(values.styles?.['19-1']).toBeUndefined();
  });

  it('reads custom number formats without turning numbers into dates', () => {
    expect(at('B21')).toMatchObject({ type: 'number', value: 1234.5678 });
    expect(values.styles?.['20-1']).toEqual({ numberFormat: '#,##0.000 "USD"' });
  });

  it('reads the cached value of a formula with its text', () => {
    expect(at('B23')).toEqual({
      coordinate: 'B23',
      rowIndex: 22,
      columnIndex: 1,
      type: 'number',
      value: 84,
      formula: 'B2*2',
    });
  });

  it('reads shared strings that SheetJS spread over CONTINUE records', () => {
    expect(strings.data).toHaveLength(401);
    expect(strings.data[399][0].value).toBe(`399: ${'ítem ✓ '.repeat(1)}`);
    expect(strings.data[400][0].value).toBe(`${'Lorem ipsum ñ ✓ '.repeat(250)}end`);
  });

  it('reads the hidden column and the merged footnote row', () => {
    expect(values.hiddenColumns).toEqual([2]);
    expect(values.mergeCells).toEqual(['A27:C27']);
  });
});

describe('sheetjs-1904.xls', () => {
  it('reads dates in the 1904 date system', () => {
    const [sheet] = parseXls(fixture('sheetjs-1904.xls')).sheets;
    expect(sheet.data[1][1]).toMatchObject({ type: 'date', value: new Date(2024, 1, 29) });
    expect(sheet.data[3][1]).toMatchObject({ type: 'date', value: new Date(1904, 0, 1) });
    expect(sheet.data[4][1]).toMatchObject({ type: 'number', value: 1462 });
  });
});

describe('detectSpreadsheetFormat and parseXlsFromFile on fixtures', () => {
  it('tells the .xls fixtures from the .xlsx fixtures', () => {
    expect(detectSpreadsheetFormat(fixture('sheetjs-values.xls'))).toBe('xls');
    expect(detectSpreadsheetFormat(fixture('sheetjs-values.xlsx'))).toBe('xlsx');
    expect(detectSpreadsheetFormat(fixture('sheetjs-xls-readings.json'))).toBe('unknown');
  });

  it('reads a Blob the same way as the bytes', async () => {
    const bytes = fixture('sheetjs-values.xls');
    await expect(parseXlsFromFile(new Blob([bytes]))).resolves.toEqual(parseXls(bytes));
  });
});
