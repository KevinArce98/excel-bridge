import { describe, it, expect } from 'vitest';
import { shiftFormula } from '../src/reader/shared-formulas';
import { cellAt, readFirstSheet } from './helpers/read';
import { buildXlsx } from './helpers/xlsx';

describe('shiftFormula', () => {
  it.each([
    ['A1*2', 1, 0, 'A2*2'],
    ['SUM(A1:B2)', 2, 1, 'SUM(B3:C4)'],
    ['$A1+A$1+$A$1', 3, 2, '$A4+C$1+$A$1'],
    ['SUM(A:A)+SUM(1:1)', 1, 1, 'SUM(B:B)+SUM(2:2)'],
    ['"A1"&A1', 1, 0, '"A1"&A2'],
    ["'My A1 sheet'!A1+Sheet2!B2", 1, 0, "'My A1 sheet'!A2+Sheet2!B3"],
    ['LOG10(A1)+Rate2024+Rate_1', 1, 0, 'LOG10(A2)+Rate2024+Rate_1'],
    ['A1-1', -1, 0, '#REF!-1'],
    ['XFD1', 0, 1, '#REF!'],
    ['a1', 1, 0, 'A2'],
    ['"say ""A1"""&B1', 1, 0, '"say ""A1"""&B2'],
  ])('shifts %s by %i rows and %i columns', (formula, rows, columns, expected) => {
    expect(shiftFormula(formula, rows, columns)).toBe(expected);
  });
});

describe('shared formulas in a sheet', () => {
  it('shifts followers across rows and columns and keeps separate groups apart', () => {
    const sheet = readFirstSheet(
      buildXlsx(
        '<sheetData><row r="1"><c r="C1"><f t="shared" ref="C1:D2" si="0">A1+$B$1</f><v>0</v></c><c r="D1"><f t="shared" si="0"/><v>0</v></c><c r="E1"><f t="shared" ref="E1:E2" si="1">SUM(A1:B1)</f><v>0</v></c></row><row r="2"><c r="C2"><f t="shared" si="0"/><v>0</v></c><c r="D2"><f t="shared" si="0"/><v>0</v></c><c r="E2"><f t="shared" si="1"/><v>0</v></c><c r="F2"><f t="shared" si="9"/><v>5</v></c></row></sheetData>'
      )
    );

    expect(cellAt(sheet, 'D1')?.formula).toBe('B1+$B$1');
    expect(cellAt(sheet, 'C2')?.formula).toBe('A2+$B$1');
    expect(cellAt(sheet, 'D2')?.formula).toBe('B2+$B$1');
    expect(cellAt(sheet, 'E2')?.formula).toBe('SUM(A2:B2)');
    expect(cellAt(sheet, 'F2')).toMatchObject({ value: 5 });
    expect(cellAt(sheet, 'F2')).not.toHaveProperty('formula');
  });
});

describe('shiftFormula leaves names alone', () => {
  it.each([
    ['Table1[A1]+A1', 'Table1[A1]+A2'],
    ['Table1[[#This Row],[Q1]]*B1', 'Table1[[#This Row],[Q1]]*B2'],
    ['S1:S3!A1', 'S1:S3!A2'],
    ['SUM(Sheet2!A1:B2)', 'SUM(Sheet2!A2:B3)'],
    ['Rate?A1+A1', 'Rate?A1+A2'],
  ])('shifts %s down one row as %s', (formula, expected) => {
    expect(shiftFormula(formula, 1, 0)).toBe(expected);
  });
});
