import { describe, expect, it } from 'vitest';
import { ExcelBridgeError, Workbook, dataValidation, parseExcel } from '../src';
import type { CellValue } from '../src';

const report = (): Workbook => {
  const wb = Workbook.create();
  wb.addSheet('Data', [
    ['Item', 'Qty', 'Price', 'Total'],
    ['Laptop', 2, 999.99, { formula: 'B2*C2' }],
    ['Dock', 1, 149.5, { formula: 'B3*C3' }],
    ['Total', null, null, { formula: 'SUM(D2:D3)', result: 2149.48 }],
  ]);
  wb.addSheet('Summary', [
    ['Grand total', { formula: 'Data!D4' }],
    ['Lines', { formula: "SUM('Data'!D2:D3)" }],
    ['Local', { formula: 'B1*2' }],
  ]);
  return wb;
};

const roundTrip = (wb: Workbook): Workbook => Workbook.fromBuffer(wb.toBuffer());

const expectInvalid = (action: () => void, message: RegExp) => {
  try {
    action();
  } catch (error) {
    expect(error).toBeInstanceOf(ExcelBridgeError);
    expect((error as ExcelBridgeError).code).toBe('INVALID_INPUT');
    expect((error as Error).message).toMatch(message);
    return;
  }
  throw new Error('expected an INVALID_INPUT error');
};

describe('Workbook.insertRows', () => {
  it('moves cells, styles and formulas in every sheet', () => {
    const wb = report();
    wb.setCellStyle('Data', 3, 0, { bold: true });
    wb.insertRows('Data', 2, 2);

    expect(wb.getSheetData('Data')).toEqual([
      ['Item', 'Qty', 'Price', 'Total'],
      ['Laptop', 2, 999.99, { formula: 'B2*C2' }],
      undefined,
      undefined,
      ['Dock', 1, 149.5, { formula: 'B5*C5' }],
      ['Total', null, null, { formula: 'SUM(D2:D5)', result: 2149.48 }],
    ]);
    expect(2 in wb.getSheetData('Data')).toBe(false);
    expect(wb.getCellStyle('Data', 5, 0)).toEqual({ bold: true });
    expect(wb.getCellStyle('Data', 3, 0)).toBeUndefined();
    expect(wb.getCellValue('Summary', 0, 1)).toEqual({ formula: 'Data!D6' });
    expect(wb.getCellValue('Summary', 1, 1)).toEqual({ formula: "SUM('Data'!D2:D5)" });
    expect(wb.getCellValue('Summary', 2, 1)).toEqual({ formula: 'B1*2' });
  });

  it('inserts one row by default and keeps the sheet readable after a round trip', () => {
    const wb = report();
    wb.insertRows('Data', 0);
    const sheet = parseExcel(wb.toBuffer()).sheets[0];
    expect(sheet.data[0] ?? []).toEqual([]);
    expect(sheet.data[1][0].value).toBe('Item');
    expect(sheet.data[4][3].formula).toBe('SUM(D3:D4)');
  });

  it('moves and grows merges, layout, rules, links, filters, names and print ranges', () => {
    const wb = report();
    wb.setMergeCells('Data', ['A1:B1', 'A2:A3', 'C5:D5']);
    wb.setRowHeight('Data', 3, 30);
    wb.setRowHidden('Data', 4);
    wb.setRowOutlineLevel('Data', 2, 1);
    wb.setFreezePane('Data', { row: 1 });
    wb.addValidation('Data', dataValidation.wholeNumber('B2:B3', 'between', 0, 99));
    wb.addValidation('Data', {
      range: 'C2',
      type: 'custom',
      formula1: 'AND(C2>0,C2<$C$4)',
    });
    wb.addConditionalFormat('Data', {
      type: 'expression',
      range: 'A2:D3',
      formula: '$D2>Summary!$B$1',
      style: { bold: true },
    });
    wb.addConditionalFormat('Data', {
      type: 'cellValue',
      range: 'D4',
      operator: 'between',
      value: { formula: '$D$2' },
      value2: { formula: '$D$3' },
      style: { italic: true },
    });
    wb.addConditionalFormat('Data', {
      type: 'cellValue',
      range: 'D2',
      operator: 'greaterThan',
      value: 5,
      style: { italic: true },
    });
    wb.addConditionalFormat('Data', {
      type: 'colorScale',
      range: 'B2:B3',
      colors: ['#FF0000', '#00FF00'],
    });
    wb.setHyperlink('Data', { range: 'A4', location: 'Data!D4' });
    wb.setHyperlink('Data', { range: 'A1', url: 'https://example.com/' });
    wb.setHyperlink('Summary', { range: 'A1', location: "'Data'!A3:B3" });
    wb.setAutoFilter('Data', { range: 'A1:D3' });
    wb.setDefinedName({ name: 'Lines', refersTo: 'Data!$A$2:$D$3' });
    wb.setDefinedName({ name: 'Other', refersTo: 'Summary!$A$1' });
    wb.setPageSetup('Data', {
      printArea: 'A1:D4,F2',
      printTitleRows: '1:3',
      printTitleColumns: 'A:B',
    });

    wb.insertRows('Data', 2, 1);

    const saved = roundTrip(wb);
    for (const book of [wb, saved]) {
      expect(book.getRowHeight('Data', 4)).toBe(30);
      expect(book.isRowHidden('Data', 5)).toBe(true);
      expect(book.isRowHidden('Data', 4)).toBe(false);
      expect(book.getRowOutlineLevel('Data', 3)).toBe(1);
      expect(book.getAutoFilter('Data')).toEqual({ range: 'A1:D4' });
      expect(book.getHyperlinks('Data')).toEqual([
        { range: 'A5', location: 'Data!D5' },
        { range: 'A1', url: 'https://example.com/' },
      ]);
      expect(book.getHyperlinks('Summary')).toEqual([{ range: 'A1', location: "'Data'!A4:B4" }]);
      expect(book.getDefinedNames()).toEqual([
        { name: 'Lines', refersTo: 'Data!$A$2:$D$4' },
        { name: 'Other', refersTo: 'Summary!$A$1' },
      ]);
      expect(book.getPageSetup('Data')).toEqual({
        printArea: 'A1:D5,F2',
        printTitleRows: '1:4',
        printTitleColumns: 'A:B',
      });
    }
    const sheet = parseExcel(wb.toBuffer()).sheets[0];
    expect(sheet.freezePane).toEqual({ row: 1 });
    expect(sheet.mergeCells).toEqual(['A1:B1', 'A2:A4', 'C6:D6']);
    expect(sheet.validations).toEqual([
      expect.objectContaining({ range: 'B2:B4', formula1: '0', formula2: '99' }),
      expect.objectContaining({ range: 'C2', formula1: 'AND(C2>0,C2<$C$5)' }),
    ]);
    expect(sheet.conditionalFormats).toEqual([
      expect.objectContaining({ range: 'A2:D4', formula: '$D2>Summary!$B$1' }),
      expect.objectContaining({
        range: 'D5',
        value: { formula: '$D$2' },
        value2: { formula: '$D$4' },
      }),
      expect.objectContaining({ range: 'D2', value: 5 }),
      expect.objectContaining({ type: 'colorScale', range: 'B2:B4' }),
    ]);
  });

  it('shifts formulas, rules and links of other sheets that point at the edited one', () => {
    const wb = report();
    wb.addValidation('Summary', { range: 'B1', type: 'list', formula1: 'Data!$A$2:$A$3' });
    wb.addConditionalFormat('Summary', {
      type: 'expression',
      range: 'B1',
      formula: 'B1>Data!$D$4',
      style: { bold: true },
    });
    wb.addConditionalFormat('Summary', {
      type: 'cellValue',
      range: 'B2',
      operator: 'equal',
      value: { formula: 'Data!$D$4' },
      style: { bold: true },
    });
    wb.insertRows('Data', 1);
    const summary = parseExcel(wb.toBuffer()).sheets[1];
    expect(summary.validations[0].formula1).toBe('Data!$A$3:$A$4');
    expect(summary.conditionalFormats).toEqual([
      expect.objectContaining({ formula: 'B1>Data!$D$5' }),
      expect.objectContaining({ value: { formula: 'Data!$D$5' } }),
    ]);
  });

  it('keeps a validation without formulas', () => {
    const wb = report();
    wb.addValidation('Data', { range: 'A4', type: 'custom' });
    wb.insertRows('Data', 1);
    expect(parseExcel(wb.toBuffer()).sheets[0].validations).toEqual([
      expect.objectContaining({ range: 'A5', type: 'custom' }),
    ]);
  });

  it('refuses to push cells or styles past the last row, like Excel', () => {
    const wb = Workbook.create();
    wb.addSheet('S', [['top']]);
    wb.setCellValue('S', 1_048_575, 0, 'bottom');
    expectInvalid(() => wb.insertRows('S', 0), /push cells past row 1048576/);
    wb.setCellValue('S', 1_048_575, 0, null);
    wb.insertRows('S', 0);
    expect(wb.getCellValue('S', 1, 0)).toBe('top');

    const styled = Workbook.create();
    styled.addSheet('S', []);
    styled.setCellStyle('S', 1_048_574, 0, { bold: true });
    expectInvalid(() => styled.insertRows('S', 5, 2), /push cells past row/);
    styled.insertRows('S', 5, 1);
    expect(styled.getCellStyle('S', 1_048_575, 0)).toEqual({ bold: true });
  });

  it('checks the sheet, the index and the count', () => {
    const wb = report();
    expect(() => wb.insertRows('Nope', 0)).toThrow(/Sheet "Nope" not found/);
    expectInvalid(
      () => wb.insertRows('Data', -1),
      /Row index -1 must be a whole number from 0 to 1048575/
    );
    expectInvalid(() => wb.insertRows('Data', 1.5), /Row index 1.5/);
    expectInvalid(() => wb.insertRows('Data', 1_048_576), /Row index 1048576/);
    expectInvalid(
      () => wb.insertRows('Data', 0, 0),
      /Count 0 must be a whole number from 1 to 1048576/
    );
    expectInvalid(
      () => wb.insertRows('Data', 10, 1_048_570),
      /Count 1048570 must be a whole number from 1 to 1048566/
    );
    expectInvalid(() => wb.deleteRows('Data', 0, -1), /Count -1/);
    expectInvalid(
      () => wb.insertColumns('Data', 16_384),
      /Column index 16384 must be a whole number from 0 to 16383/
    );
  });

  it('does not double-shift a row array that appears twice', () => {
    const shared: CellValue[] = [{ formula: 'A3' }];
    const wb = Workbook.create();
    wb.addSheet('S', [shared, shared]);
    wb.insertRows('S', 2);
    expect(wb.getSheetData('S')).toEqual([[{ formula: 'A4' }], [{ formula: 'A4' }]]);
    expect(shared).toEqual([{ formula: 'A3' }]);
  });
});

describe('Workbook.deleteRows', () => {
  it('removes rows, turns lost references into #REF! and shrinks ranges', () => {
    const wb = report();
    wb.setCellStyle('Data', 3, 3, { bold: true });
    wb.setCellStyle('Data', 1, 3, { italic: true });
    wb.deleteRows('Data', 1);

    expect(wb.getSheetData('Data')).toEqual([
      ['Item', 'Qty', 'Price', 'Total'],
      ['Dock', 1, 149.5, { formula: 'B2*C2' }],
      ['Total', null, null, { formula: 'SUM(D2:D2)', result: 2149.48 }],
    ]);
    expect(wb.getCellStyle('Data', 2, 3)).toEqual({ bold: true });
    expect(wb.getCellStyle('Data', 0, 3)).toBeUndefined();
    expect(wb.getCellValue('Summary', 0, 1)).toEqual({ formula: 'Data!D3' });
    expect(wb.getCellValue('Summary', 1, 1)).toEqual({ formula: "SUM('Data'!D2:D2)" });

    wb.deleteRows('Data', 1, 2);
    expect(wb.getSheetData('Data')).toEqual([['Item', 'Qty', 'Price', 'Total']]);
    expect(wb.getCellValue('Summary', 0, 1)).toEqual({ formula: 'Data!#REF!' });
    expect(wb.getCellValue('Summary', 1, 1)).toEqual({ formula: "SUM('Data'!#REF!)" });
  });

  it('shrinks or drops merges, rules, links, filters and print ranges', () => {
    const wb = report();
    wb.setMergeCells('Data', ['A2:A3', 'B2:C2', 'A4:D4']);
    wb.addValidation('Data', {
      range: 'B2:B3 D2',
      type: 'whole',
      operator: 'greaterThan',
      formula1: '0',
    });
    wb.addValidation('Data', {
      range: 'C2',
      type: 'whole',
      operator: 'greaterThan',
      formula1: '0',
    });
    wb.addConditionalFormat('Data', {
      type: 'colorScale',
      range: 'C2:C3',
      colors: ['#FF0000', '#00FF00'],
    });
    wb.addConditionalFormat('Data', {
      type: 'colorScale',
      range: 'B2',
      colors: ['#FF0000', '#00FF00'],
    });
    wb.setHyperlink('Data', { range: 'A2', url: 'https://example.com/a' });
    wb.setHyperlink('Data', { range: 'A4', url: 'https://example.com/b' });
    wb.setAutoFilter('Data', { range: 'A2:D2' });
    wb.setRowHeight('Data', 1, 25);
    wb.setRowHeight('Data', 3, 35);
    wb.setRowHidden('Data', 1);
    wb.setPageSetup('Data', { printArea: 'A2:D2,A1:D4', printTitleRows: '2:2' });
    wb.setDefinedName({ name: 'Gone', refersTo: 'Data!$A$2' });

    wb.deleteRows('Data', 1);

    expect(wb.getAutoFilter('Data')).toBeUndefined();
    expect(wb.getHyperlinks('Data')).toEqual([{ range: 'A3', url: 'https://example.com/b' }]);
    expect(wb.getRowHeight('Data', 1)).toBeUndefined();
    expect(wb.getRowHeight('Data', 2)).toBe(35);
    expect(wb.isRowHidden('Data', 1)).toBe(false);
    expect(wb.getPageSetup('Data')).toEqual({ printArea: 'A1:D3' });
    expect(wb.getDefinedNames()).toEqual([{ name: 'Gone', refersTo: 'Data!#REF!' }]);
    const sheet = parseExcel(wb.toBuffer()).sheets[0];
    expect(sheet.mergeCells).toEqual(['A3:D3']);
    expect(sheet.validations.map(validation => validation.range)).toEqual(['B2']);
    expect(sheet.conditionalFormats?.map(format => format.range)).toEqual(['C2']);
  });

  it('drops the print area when every range is deleted', () => {
    const wb = report();
    wb.setPageSetup('Data', { printArea: 'A2:D3' });
    wb.deleteRows('Data', 1, 2);
    expect(wb.getPageSetup('Data')).toEqual({});
  });
});

describe('Workbook columns', () => {
  it('inserts columns and moves widths, hidden columns, outline levels and styles', () => {
    const wb = report();
    wb.setColumnWidths('Data', [10, 20, 30, 40]);
    wb.setColumnHidden('Data', 2);
    wb.setColumnOutlineLevel('Data', 3, 2);
    wb.setCellStyle('Data', 0, 2, { bold: true });
    wb.setPageSetup('Data', { printTitleColumns: 'A:C', printTitleRows: '1:1' });
    wb.insertColumns('Data', 1, 2);

    expect(wb.getSheetData('Data')[1]).toEqual([
      'Laptop',
      undefined,
      undefined,
      2,
      999.99,
      { formula: 'D2*E2' },
    ]);
    expect(1 in wb.getSheetData('Data')[1]).toBe(false);
    expect(wb.getCellValue('Data', 3, 5)).toEqual({ formula: 'SUM(F2:F3)', result: 2149.48 });
    expect(wb.getCellValue('Summary', 0, 1)).toEqual({ formula: 'Data!F4' });
    expect(wb.isColumnHidden('Data', 4)).toBe(true);
    expect(wb.isColumnHidden('Data', 2)).toBe(false);
    expect(wb.getColumnOutlineLevel('Data', 5)).toBe(2);
    expect(wb.getCellStyle('Data', 0, 4)).toEqual({ bold: true });
    expect(wb.getPageSetup('Data')).toEqual({ printTitleColumns: 'A:E', printTitleRows: '1:1' });
    const saved = roundTrip(wb);
    expect(saved.getCellValue('Data', 1, 5)).toEqual({ formula: 'D2*E2' });
    expect(saved.isColumnHidden('Data', 4)).toBe(true);
  });

  it('deletes columns', () => {
    const wb = report();
    wb.setColumnWidths('Data', [10, 20, 30, 40]);
    wb.setMergeCells('Data', ['A1:B1', 'B2:C2']);
    wb.deleteColumns('Data', 1, 2);

    expect(wb.getSheetData('Data')).toEqual([
      ['Item', 'Total'],
      ['Laptop', { formula: '#REF!*#REF!' }],
      ['Dock', { formula: '#REF!*#REF!' }],
      ['Total', { formula: 'SUM(B2:B3)', result: 2149.48 }],
    ]);
    expect(wb.getCellValue('Summary', 0, 1)).toEqual({ formula: 'Data!B4' });
    const sheet = parseExcel(wb.toBuffer()).sheets[0];
    expect(sheet.mergeCells).toBeUndefined();
    expect(sheet.columnWidths).toEqual([10, 40]);
  });

  it('inserts columns in a sparse sheet without widths', () => {
    const wb = Workbook.create();
    wb.addSheet('S', []);
    wb.setCellValue('S', 2, 1, 'x');
    wb.insertColumns('S', 0);
    expect(wb.getCellValue('S', 2, 2)).toBe('x');
    expect(0 in wb.getSheetData('S')).toBe(false);
  });

  it('refuses to push cells past the last column', () => {
    const wb = Workbook.create();
    wb.addSheet('S', []);
    wb.setCellValue('S', 0, 16_383, 'edge');
    expectInvalid(() => wb.insertColumns('S', 0), /push cells past column 16384/);
  });
});

describe('Workbook.duplicateRow', () => {
  const invoice = (): Workbook => {
    const wb = Workbook.create();
    wb.addSheet('Invoice', [
      ['Item', 'Qty', 'Price', 'Total', 'Running'],
      ['{{item}}', 1, 10, { formula: 'B2*C2', result: 10 }, { formula: 'SUM($D$2:D2)' }],
      ['Total', null, null, { formula: 'SUM(D2:D2)' }],
    ]);
    wb.addSheet('Summary', [[{ formula: 'Invoice!D3' }, { formula: 'SUM(Invoice!D2:D2)' }]]);
    wb.setCellStyle('Invoice', 1, 2, { numberFormat: '0.00', background: '#FFFF00' });
    wb.setRowHeight('Invoice', 1, 22);
    wb.setRowOutlineLevel('Invoice', 1, 1);
    wb.setMergeCells('Invoice', ['F2:G2', 'A3:C3']);
    wb.setHyperlink('Invoice', { range: 'A2', url: 'https://example.com/item' });
    wb.addValidation('Invoice', {
      range: 'B2',
      type: 'whole',
      operator: 'greaterThan',
      formula1: '0',
    });
    wb.addConditionalFormat('Invoice', {
      type: 'expression',
      range: 'D2',
      formula: 'SUM($D$2:$D2)>100',
      style: { bold: true },
    });
    wb.setDefinedName({ name: 'Lines', refersTo: 'Invoice!$A$2:$E$2' });
    return wb;
  };

  it('copies the row below itself with values, styles, height and translated formulas', () => {
    const wb = invoice();
    wb.duplicateRow('Invoice', 1, 2);

    expect(wb.getSheetData('Invoice')).toEqual([
      ['Item', 'Qty', 'Price', 'Total', 'Running'],
      ['{{item}}', 1, 10, { formula: 'B2*C2', result: 10 }, { formula: 'SUM($D$2:D2)' }],
      ['{{item}}', 1, 10, { formula: 'B3*C3' }, { formula: 'SUM($D$2:D3)' }],
      ['{{item}}', 1, 10, { formula: 'B4*C4' }, { formula: 'SUM($D$2:D4)' }],
      ['Total', null, null, { formula: 'SUM(D2:D4)' }],
    ]);
    expect(wb.getCellStyle('Invoice', 3, 2)).toEqual({
      numberFormat: '0.00',
      background: '#FFFF00',
    });
    expect(wb.getRowHeight('Invoice', 2)).toBe(22);
    expect(wb.getRowOutlineLevel('Invoice', 3)).toBe(1);
    expect(wb.getCellValue('Summary', 0, 0)).toEqual({ formula: 'Invoice!D5' });
    expect(wb.getCellValue('Summary', 0, 1)).toEqual({ formula: 'SUM(Invoice!D2:D4)' });
    expect(wb.getDefinedNames()).toEqual([{ name: 'Lines', refersTo: 'Invoice!$A$2:$E$4' }]);
    expect(wb.getHyperlinks('Invoice').map(link => link.range)).toEqual(['A2', 'A3', 'A4']);

    const sheet = parseExcel(wb.toBuffer()).sheets[0];
    expect(sheet.mergeCells).toEqual(['F2:G2', 'A5:C5', 'F3:G3', 'F4:G4']);
    expect(sheet.validations.map(validation => validation.range)).toEqual(['B2:B4']);
    expect(sheet.conditionalFormats).toEqual([
      expect.objectContaining({ range: 'D2:D4', formula: 'SUM($D$2:$D2)>100' }),
    ]);
  });

  it('copies a hidden row as hidden and duplicates once by default', () => {
    const wb = invoice();
    wb.setRowHidden('Invoice', 1);
    wb.duplicateRow('Invoice', 1);
    expect(wb.isRowHidden('Invoice', 2)).toBe(true);
    expect(wb.getCellValue('Invoice', 3, 0)).toBe('Total');
  });

  it('copies an empty row as an empty row', () => {
    const wb = Workbook.create();
    wb.addSheet('S', [['a'], undefined as unknown as CellValue[], ['b']]);
    wb.duplicateRow('S', 1, 2);
    expect(wb.getSheetData('S')).toEqual([['a'], undefined, undefined, undefined, ['b']]);
  });

  it('checks the index and leaves room for the copies', () => {
    const wb = invoice();
    expectInvalid(
      () => wb.duplicateRow('Invoice', 1_048_575),
      /Row index 1048575 must be a whole number from 0 to 1048574/
    );
    expectInvalid(
      () => wb.duplicateRow('Invoice', 1_048_570, 6),
      /Count 6 must be a whole number from 1 to 5/
    );
    expectInvalid(() => wb.duplicateRow('Invoice', 0, 0), /Count 0/);
  });
});

describe('Workbook line edits on unreadable ranges', () => {
  it('throws before changing anything', () => {
    const wb = report();
    wb.setMergeCells('Data', ['A1:B1', 'nope']);
    expectInvalid(() => wb.insertRows('Data', 0), /Invalid range format: nope/);
    expect(wb.getCellValue('Summary', 0, 1)).toEqual({ formula: 'Data!D4' });

    const rules = report();
    rules.addValidation('Data', { range: 'A1 ??', type: 'custom', formula1: 'TRUE' });
    expectInvalid(() => rules.deleteRows('Data', 0), /Invalid range format/);
    expect(rules.getCellValue('Data', 0, 0)).toBe('Item');
  });
});
