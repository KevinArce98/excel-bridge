import { describe, expect, it } from 'vitest';
import { excelToOpenFormula, openFormulaToExcel } from '../src/ods/formula';

describe('openFormulaToExcel', () => {
  it.each([
    ['of:=[.A1]+[.B2]', 'A1+B2'],
    ['of:=SUM([.A1:.B10])', 'SUM(A1:B10)'],
    ['of:=SUM([.$A$1:.$B$10];[.C1])', 'SUM($A$1:$B$10,C1)'],
    ['of:=[$Sheet2.A1]', 'Sheet2!A1'],
    ['of:=SUM([$Sheet2.A1:.B2])', 'SUM(Sheet2!A1:B2)'],
    ["of:=[$'My Sheet'.A1]", "'My Sheet'!A1"],
    ["of:=[$'It''s'.A1]", "'It''s'!A1"],
    ['of:=[$A1.B2]', "'A1'!B2"],
    ['of:=[$R2C3.A1]', "'R2C3'!A1"],
    ['of:=[$Q1.2024.A1]', 'Q1.2024!A1'],
    ['of:=SUM([$Sheet1.A1:$Sheet3.A1])', 'SUM(Sheet1:Sheet3!A1:A1)'],
    ["of:=SUM([$'Jan 1'.A1:$Feb.B2])", "SUM('Jan 1:Feb'!A1:B2)"],
    ['of:=SUM([$Sheet1.A1:$Sheet1.B2])', 'SUM(Sheet1!A1:B2)'],
    ['of:=SUM([.A:.A])', 'SUM(A:A)'],
    ['of:=SUM([.1:.3])', 'SUM(1:3)'],
    ['of:=[.#REF!]+1', '#REF!+1'],
    ['of:=IF([.A1]>0;"a;b";"c""d")', 'IF(A1>0,"a;b","c""d")'],
    ['of:={1;2;3|4;5;6}', '{1,2,3;4,5,6}'],
    ['of:=SUM(([.A1]~[.B1]))', 'SUM((A1,B1))'],
    ['of:=SUM([.A1:.B5]![.B2:.C3])', 'SUM(A1:B5 B2:C3)'],
    ['of:=COM.MICROSOFT.CONCAT([.A1];[.B1])', 'CONCAT(A1,B1)'],
    ['of:=TRUE()', 'TRUE'],
    ['of:=IF(FALSE();1;2)', 'IF(FALSE,1,2)'],
    ['of:=TRUE', 'TRUE'],
    ['of:=TRUE(1)', 'TRUE(1)'],
    ['of:=NA()', 'NA()'],
    ['of:=#N/A', '#N/A'],
    ['of:=#DIV/0!+#NAME?', '#DIV/0!+#NAME?'],
    ['of:=#WRONG', '#WRONG'],
    ['of:=MyName*2', 'MyName*2'],
    ['of:=1.5E+3%', '1.5E+3%'],
    ['oooc:=[.A1]', 'A1'],
    ['msoxl:=SUM(A1:B2)', 'SUM(A1:B2)'],
    ['=SUM([.A1])', 'SUM(A1)'],
    ['SUM([.A1])', 'SUM(A1)'],
    ['of:=SUM(Other![.A1:.A2])', 'SUM(Other!A1:A2)'],
    ["of:='My Sheet'![.A1]", "'My Sheet'!A1"],
    ['of:=[.A1', '[.A1'],
    ['of:=[nonsense]', '[nonsense]'],
    ['of:=[.A1:.B2:.C3]', '[.A1:.B2:.C3]'],
    ['of:=[.]', '[.]'],
    ['of:="unterminated', '"unterminated'],
    ["of:=['file:///a.ods'#$Sheet1.A1]", "['file:///a.ods'#$Sheet1.A1]"],
  ])('%s becomes %s', (source, expected) => {
    expect(openFormulaToExcel(source)).toBe(expected);
  });
});

describe('excelToOpenFormula', () => {
  it.each([
    ['A1+B2', 'of:=[.A1]+[.B2]'],
    ['SUM(A1:B10)', 'of:=SUM([.A1:.B10])'],
    ['sum($a$1:b$10,c1)', 'of:=sum([.$A$1:.B$10];[.C1])'],
    ['Sheet2!A1', 'of:=[$Sheet2.A1]'],
    ["'My Sheet'!A1:B2", "of:=[$'My Sheet'.A1:.B2]"],
    ["'It''s'!A1", "of:=[$'It''s'.A1]"],
    ['Q1.2024!A1', "of:=[$'Q1.2024'.A1]"],
    ["'A1'!B2", "of:=[$'A1'.B2]"],
    ['SUM(Sheet1:Sheet3!A1)', 'of:=SUM([$Sheet1.A1:$Sheet3.A1])'],
    ['SUM(Sheet1:Sheet3!A1:B2)', 'of:=SUM([$Sheet1.A1:$Sheet3.B2])'],
    ['SUM(A:A)', 'of:=SUM([.A:.A])'],
    ['SUM($1:$3)', 'of:=SUM([.$1:.$3])'],
    ['IF(A1>0,"a,b","c""d")', 'of:=IF([.A1]>0;"a,b";"c""d")'],
    ['{1,2,3;4,5,6}', 'of:={1;2;3|4;5;6}'],
    ['SUM((A1,B1))', 'of:=SUM(([.A1]~[.B1]))'],
    ['_xlfn.CONCAT(A1,B1)', 'of:=COM.MICROSOFT.CONCAT([.A1];[.B1])'],
    ['_xlfn._xlws.SORT(A1:A3)', 'of:=COM.MICROSOFT.SORT([.A1:.A3])'],
    ['IF(TRUE,FALSE,true)', 'of:=IF(TRUE();FALSE();TRUE())'],
    ['TRUE()', 'of:=TRUE()'],
    ['LOG10(A1)+ATAN2(1,2)', 'of:=LOG10([.A1])+ATAN2(1;2)'],
    ['MyName*2+Sales2024', 'of:=MyName*2+Sales2024'],
    ['#REF!+#N/A+#WRONG', 'of:=#REF!+#N/A+#WRONG'],
    ['1.5E+3%+.5', 'of:=1.5E+3%+.5'],
    ['"unterminated', 'of:="unterminated'],
    ["'broken", "of:='broken"],
    ['A1,B1', 'of:=[.A1]~[.B1]'],
    ['{1;2}', 'of:={1|2}'],
    ['XFD1048576+$1048576:$1048576', 'of:=[.XFD1048576]+[.$1048576:.$1048576]'],
    ['ÉTÉ!A1+café', "of:=[$'ÉTÉ'.A1]+café"],
  ])('%s becomes %s', (source, expected) => {
    expect(excelToOpenFormula(source)).toBe(expected);
  });

  it.each([
    'SUM(A1:B10)*2',
    "'My Sheet'!A1+Sheet2!$B$2",
    'IF(A1>0,"x","y")',
    'SUM(Sheet1:Sheet3!A1:B2)',
    'SUM(A:A)+SUM(1:1)',
    '{1,2;3,4}',
    'CONCAT(A1,B1)',
    'IF(TRUE,1,2)',
  ])('round trips %s', formula => {
    expect(openFormulaToExcel(excelToOpenFormula(formula))).toBe(formula);
  });

  it('stays fast on a long run of digits', () => {
    const digits = '9'.repeat(200_000);
    const started = performance.now();
    expect(excelToOpenFormula(digits)).toBe(`of:=${digits}`);
    expect(excelToOpenFormula(`A${digits}`)).toBe(`of:=A${digits}`);
    expect(performance.now() - started).toBeLessThan(200);
  });
});
