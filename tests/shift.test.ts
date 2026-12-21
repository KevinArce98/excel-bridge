import { describe, expect, it } from 'vitest';
import {
  rewriteReferences,
  shiftFormula,
  shiftIndex,
  shiftRangeText,
  shiftSpan,
  shiftSqref,
  translateFormula,
} from '../src/core/shift';
import type { GridShift } from '../src/core/shift';

const rows = (index: number, count: number, extra: Partial<GridShift> = {}): GridShift => ({
  sheet: 'Data',
  axis: 'row',
  index,
  count,
  ...extra,
});

const columns = (index: number, count: number): GridShift => ({
  sheet: 'Data',
  axis: 'col',
  index,
  count,
});

const insertTwoAtRow5 = rows(4, 2);
const deleteRows5And6 = rows(4, -2);

describe('shiftSpan', () => {
  it('moves spans at or below an insertion and grows spans across it', () => {
    expect(shiftSpan(4, 9, insertTwoAtRow5)).toEqual([6, 11]);
    expect(shiftSpan(0, 9, insertTwoAtRow5)).toEqual([0, 11]);
    expect(shiftSpan(0, 3, insertTwoAtRow5)).toEqual([0, 3]);
  });

  it('does not grow a single cell that crosses nothing', () => {
    expect(shiftSpan(0, 9, insertTwoAtRow5, false)).toEqual([0, 9]);
  });

  it('grows spans ending right above a duplicated line only in duplicate mode', () => {
    expect(shiftSpan(1, 3, insertTwoAtRow5)).toEqual([1, 3]);
    expect(shiftSpan(1, 3, rows(4, 2, { duplicate: true }))).toEqual([1, 5]);
    expect(shiftSpan(3, 3, rows(4, 2, { duplicate: true }), false)).toEqual([3, 3]);
  });

  it('shrinks, moves or removes spans on deletion', () => {
    expect(shiftSpan(0, 3, deleteRows5And6)).toEqual([0, 3]);
    expect(shiftSpan(6, 9, deleteRows5And6)).toEqual([4, 7]);
    expect(shiftSpan(4, 5, deleteRows5And6)).toBeUndefined();
    expect(shiftSpan(0, 9, deleteRows5And6)).toEqual([0, 7]);
    expect(shiftSpan(5, 9, deleteRows5And6)).toEqual([4, 7]);
    expect(shiftSpan(2, 4, deleteRows5And6)).toEqual([2, 3]);
  });

  it('clips at the edge of the grid and drops what is pushed off', () => {
    expect(shiftSpan(0, 1_048_575, insertTwoAtRow5)).toEqual([0, 1_048_575]);
    expect(shiftSpan(1_048_575, 1_048_575, insertTwoAtRow5)).toBeUndefined();
    expect(shiftSpan(16_383, 16_383, columns(0, 1))).toBeUndefined();
  });

  it('maps single indexes', () => {
    expect(shiftIndex(3, insertTwoAtRow5)).toBe(3);
    expect(shiftIndex(4, insertTwoAtRow5)).toBe(6);
    expect(shiftIndex(5, deleteRows5And6)).toBeUndefined();
  });
});

describe('shiftFormula on inserted rows', () => {
  const shift = (formula: string, host = 'Data') => shiftFormula(formula, insertTwoAtRow5, host);

  it.each([
    ['A5', 'A7'],
    ['A4', 'A4'],
    ['$A$5', '$A$7'],
    ['A$5', 'A$7'],
    ['$A5', '$A7'],
    ['SUM(A1:A10)', 'SUM(A1:A12)'],
    ['SUM(A5:A10)', 'SUM(A7:A12)'],
    ['SUM(A1:A4)', 'SUM(A1:A4)'],
    ['SUM($A$1:$A$10)', 'SUM($A$1:$A$12)'],
    ['A10:A1', 'A12:A1'],
    ['A:A', 'A:A'],
    ['$A:$C', '$A:$C'],
    ['5:5', '7:7'],
    ['$3:$6', '$3:$8'],
    ['$1:$4', '$1:$4'],
    ['A5#', 'A7#'],
    ['@A5:A9', '@A7:A11'],
    ['A1:A3 A2:B9', 'A1:A3 A2:B11'],
    ['(A5,B6)', '(A7,B8)'],
    ['IF(ISERROR(A5),#N/A,A5)', 'IF(ISERROR(A7),#N/A,A7)'],
    ['1E5+0.5+A5', '1E5+0.5+A7'],
    ['TAX2024+TAXES', 'TAX2026+TAXES'],
    ['a5+b6', 'A7+B8'],
  ])('%s becomes %s', (formula, expected) => {
    expect(shift(formula)).toBe(expected);
  });

  it('leaves text, function names, names and structured references alone', () => {
    expect(shift('"A5"&A5')).toBe('"A5"&A7');
    expect(shift('"say ""A5"""&B5')).toBe('"say ""A5"""&B7');
    expect(shift('LOG10(A5)+ATAN2(1,2)')).toBe('LOG10(A7)+ATAN2(1,2)');
    expect(shift('A1:LOG10(A5)')).toBe('A1:LOG10(A7)');
    expect(shift('_xlfn.XLOOKUP(A5,B:B,C:C)')).toBe('_xlfn.XLOOKUP(A7,B:B,C:C)');
    expect(shift('Table1[Col]+A5')).toBe('Table1[Col]+A7');
    expect(shift('Table1[[#This Row],[A5]]')).toBe('Table1[[#This Row],[A5]]');
    expect(shift('Sales+A')).toBe('Sales+A');
    expect(shift('TEXT(A5,"#,##0")')).toBe('TEXT(A7,"#,##0")');
  });

  it('follows the sheet a reference points at', () => {
    expect(shift('Other!A5')).toBe('Other!A5');
    expect(shift('Data!A5')).toBe('Data!A7');
    expect(shift("'Data'!A5:B9")).toBe("'Data'!A7:B11");
    expect(shift('data!A5')).toBe('data!A7');
    expect(shift('A5', 'Other')).toBe('A5');
    expect(shift('Data!A5+A5', 'Other')).toBe('Data!A7+A5');
    expect(shiftFormula('Data!A5', insertTwoAtRow5)).toBe('Data!A7');
    expect(shiftFormula('A5', insertTwoAtRow5)).toBe('A5');
  });

  it('handles quoted sheet names with spaces, apostrophes and letters outside ASCII', () => {
    const shiftOn = (sheet: string, formula: string) =>
      shiftFormula(formula, { ...insertTwoAtRow5, sheet }, 'Elsewhere');
    expect(shiftOn('My Sheet', "'My Sheet'!A5")).toBe("'My Sheet'!A7");
    expect(shiftOn("O'Brien", "SUM('O''Brien'!A1:A9)")).toBe("SUM('O''Brien'!A1:A11)");
    expect(shiftOn('Données', 'Données!B5*2')).toBe('Données!B7*2');
  });

  it('skips 3D, external and broken references', () => {
    expect(shift('SUM(Data:Other!A5)')).toBe('SUM(Data:Other!A5)');
    expect(shift('SUM(Jan:Dec!A5)')).toBe('SUM(Jan:Dec!A5)');
    expect(shift("SUM('Data:Other'!A5)")).toBe("SUM('Data:Other'!A5)");
    expect(shift('[1]Data!A5')).toBe('[1]Data!A5');
    expect(shift("'[Book.xlsx]Data'!A5")).toBe("'[Book.xlsx]Data'!A5");
    expect(shift('#REF!A5+A5')).toBe('#REF!A5+A7');
    expect(shift('Data!#REF!')).toBe('Data!#REF!');
  });

  it('turns references pushed off the grid into #REF!', () => {
    expect(shift('A1048575')).toBe('#REF!');
    expect(shift('A1:A1048576')).toBe('A1:A1048576');
    expect(shift('Data!A1048576')).toBe('Data!#REF!');
  });
});

describe('shiftFormula on deleted rows', () => {
  const shift = (formula: string) => shiftFormula(formula, deleteRows5And6, 'Data');

  it.each([
    ['A5', '#REF!'],
    ['A6', '#REF!'],
    ['A7', 'A5'],
    ['A4', 'A4'],
    ['$A$7', '$A$5'],
    ['SUM(A1:A10)', 'SUM(A1:A8)'],
    ['SUM(A5:A6)', 'SUM(#REF!)'],
    ['SUM(A5:A10)', 'SUM(A5:A8)'],
    ['SUM(A3:A5)', 'SUM(A3:A4)'],
    ['Data!A5', 'Data!#REF!'],
    ["'Data'!A7", "'Data'!A5"],
    ['5:6', '#REF!'],
    ['4:5', '4:4'],
    ['A:A', 'A:A'],
  ])('%s becomes %s', (formula, expected) => {
    expect(shift(formula)).toBe(expected);
  });
});

describe('shiftFormula on columns', () => {
  it('shifts column parts and keeps rows', () => {
    const insert = (formula: string) => shiftFormula(formula, columns(1, 1), 'Data');
    expect(insert('B1')).toBe('C1');
    expect(insert('A1')).toBe('A1');
    expect(insert('$B$1+B$2')).toBe('$C$1+C$2');
    expect(insert('SUM(A1:C1)')).toBe('SUM(A1:D1)');
    expect(insert('B:B')).toBe('C:C');
    expect(insert('1:1')).toBe('1:1');
    expect(insert('XFD1')).toBe('#REF!');
    expect(insert('A:XFD')).toBe('A:XFD');
  });

  it('removes deleted columns', () => {
    const remove = (formula: string) => shiftFormula(formula, columns(1, -2), 'Data');
    expect(remove('B1')).toBe('#REF!');
    expect(remove('D1')).toBe('B1');
    expect(remove('SUM(A1:E1)')).toBe('SUM(A1:C1)');
    expect(remove('B:C')).toBe('#REF!');
  });
});

describe('duplicate mode', () => {
  const duplicate = rows(5, 2, { duplicate: true });
  const shift = (formula: string) => shiftFormula(formula, duplicate, 'Data');

  it('grows ranges that end on the copied row and leaves single cells', () => {
    expect(shift('SUM(D2:D5)')).toBe('SUM(D2:D7)');
    expect(shift('SUM(D5:D5)')).toBe('SUM(D5:D7)');
    expect(shift('D5')).toBe('D5');
    expect(shift('D6')).toBe('D8');
    expect(shift('SUM(D2:D4)')).toBe('SUM(D2:D4)');
  });
});

describe('translateFormula', () => {
  it('moves relative parts like a copy and keeps absolute ones', () => {
    expect(translateFormula('B5*C5', 1, 0)).toBe('B6*C6');
    expect(translateFormula('$A$1+A1', 1, 0)).toBe('$A$1+A2');
    expect(translateFormula('SUM($D$2:D5)', 2, 0)).toBe('SUM($D$2:D7)');
    expect(translateFormula("'My Sheet'!B2", 1, 0)).toBe("'My Sheet'!B3");
    expect(translateFormula('A:A+1:1', 1, 1)).toBe('B:B+2:2');
    expect(translateFormula('B5*C5', 0, 0)).toBe('B5*C5');
  });

  it('writes #REF! for references that leave the grid', () => {
    expect(translateFormula('A1048576', 1, 0)).toBe('#REF!');
    expect(translateFormula('A1:B2', -1, 0)).toBe('#REF!');
    expect(translateFormula('A1:B2', 0, -1)).toBe('#REF!');
  });
});

describe('ranges and sqref lists', () => {
  it('shifts each range of a list and drops the removed ones', () => {
    expect(shiftSqref('A1:A10 C5', insertTwoAtRow5)).toBe('A1:A12 C7');
    expect(shiftSqref(' A5:B6  C9 ', deleteRows5And6)).toBe('C7');
    expect(shiftSqref('A5:B6', deleteRows5And6)).toBeUndefined();
  });

  it('shifts a single range or removes it', () => {
    expect(shiftRangeText('$B$5:$C$9', insertTwoAtRow5)).toBe('B7:C11');
    expect(shiftRangeText('B5', deleteRows5And6)).toBeUndefined();
    expect(shiftRangeText('B3:B4', rows(4, 1, { duplicate: true }), false)).toBe('B3:B4');
  });
});

describe('rewriteReferences', () => {
  it('reports the sheet, kind and absolute parts of every reference', () => {
    const seen: unknown[] = [];
    rewriteReferences("SUM('My Sheet'!$A$1:B2)+Data!C:C+3:3+[1]X!A1+A1", reference => {
      seen.push(reference);
      return undefined;
    });
    expect(seen).toEqual([
      {
        sheet: 'My Sheet',
        start: { col: 0, row: 0, colAbsolute: true, rowAbsolute: true },
        end: { col: 1, row: 1, colAbsolute: false, rowAbsolute: false },
      },
      {
        sheet: 'Data',
        start: { col: 2, colAbsolute: false, rowAbsolute: false },
        end: { col: 2, colAbsolute: false, rowAbsolute: false },
      },
      {
        sheet: undefined,
        start: { row: 2, colAbsolute: false, rowAbsolute: false },
        end: { row: 2, colAbsolute: false, rowAbsolute: false },
      },
      { sheet: null, start: { col: 0, row: 0, colAbsolute: false, rowAbsolute: false } },
      { sheet: undefined, start: { col: 0, row: 0, colAbsolute: false, rowAbsolute: false } },
    ]);
  });

  it('copies unterminated strings, brackets and quotes as they are', () => {
    const keep = () => 'X';
    expect(rewriteReferences('"A1', keep)).toBe('"A1');
    expect(rewriteReferences('Table1[A1', keep)).toBe('Table1[A1');
    expect(rewriteReferences("'Sheet", keep)).toBe("'Sheet");
    expect(rewriteReferences("'quoted'A1", keep)).toBe("'quoted'X");
    expect(rewriteReferences('ZZZZ1+XFE1+A0+A10000000', keep)).toBe('ZZZZ1+XFE1+A0+A10000000');
  });
});
