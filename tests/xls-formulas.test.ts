import { describe, expect, it } from 'vitest';
import * as XLSX from '@e965/xlsx';
import * as EB from '../src/sheetjs';
import { parseXls } from '../src';
import type { ParsedSheet } from '../src';
import { makeRng } from './helpers/random-xml';
import {
  CLASS,
  FORMULA_RECORD,
  RECORD,
  addInBookRecord,
  arrayData,
  arrayFormulaRecord,
  buildXls,
  externalBookRecord,
  externalNameRecord,
  externalSheetRecord,
  formulaResult,
  nameRecord,
  ptg,
  record,
  selfBookRecord,
  sharedFormulaRecord,
  tokenFormulaRecord,
  u16,
  unicodeString,
} from './helpers/xls';
import type { Bytes } from './helpers/xls';

const SHEETS = ['Sheet1', 'My Data', 'Q1', 'A1', 'R2C3', "O'Brien"];

const XTI = {
  firstSheet: 0,
  myData: 1,
  span: 2,
  addIn: 3,
  external: 4,
  deleted: 5,
  workbook: 6,
  quotedSpan: 7,
  cellLike: 8,
  r1c1Like: 9,
  apostrophe: 10,
  externalSpan: 11,
  plainSpan: 12,
} as const;

const linkGlobals = (): Uint8Array[] => [
  selfBookRecord(SHEETS.length),
  addInBookRecord(),
  externalNameRecord('_xlfn.IFERROR'),
  externalNameRecord('EDATE'),
  externalBookRecord('\u0001Budget.xls', ['Plan', 'Long Name']),
  externalNameRecord('Remote'),
  externalSheetRecord([
    [0, 0, 0],
    [0, 1, 1],
    [0, 0, 2],
    [1, 0xfffe, 0xfffe],
    [2, 1, 1],
    [0, 0xffff, 0xffff],
    [0, 0xfffe, 0xfffe],
    [0, 1, 2],
    [0, 3, 3],
    [0, 4, 4],
    [0, 5, 5],
    [2, 0, 1],
    [0, 2, 3],
  ]),
  nameRecord('Totals', ptg.area3d(XTI.firstSheet, [0, 3, 0, 0])),
  nameRecord('\u0006', ptg.area3d(XTI.firstSheet, [0, 3, 0, 0]), { builtIn: true, sheet: 1 }),
  nameRecord('Local', ptg.int(1), { sheet: 1 }),
];

interface Case {
  tokens: Bytes;
  extra?: Bytes;
  formula: string;
  sheetjs?: string | null;
}

const value = (tokens: Bytes) => [...tokens].map(byte => byte);

const CASES: Record<string, Case> = {
  'a reference times a number': {
    tokens: [...ptg.ref(0, 0, {}, CLASS.value), ...ptg.int(2), ...ptg.mul()],
    formula: 'A1*2',
  },
  'absolute and mixed references': {
    tokens: [
      ...ptg.ref(4, 2, { rowAbsolute: true, columnAbsolute: true }, CLASS.value),
      ...ptg.ref(4, 2, { rowAbsolute: true }, CLASS.value),
      ...ptg.add(),
      ...ptg.ref(4, 2, { columnAbsolute: true }, CLASS.value),
      ...ptg.sub(),
    ],
    formula: '$C$5+C$5-$C5',
  },
  'every binary operator': {
    tokens: [
      ...ptg.int(1),
      ...ptg.int(2),
      ...ptg.div(),
      ...ptg.int(3),
      ...ptg.power(),
      ...ptg.int(4),
      ...ptg.concat(),
      ...ptg.int(5),
      ...ptg.lt(),
      ...ptg.int(6),
      ...ptg.le(),
      ...ptg.int(7),
      ...ptg.eq(),
      ...ptg.int(8),
      ...ptg.ge(),
      ...ptg.int(9),
      ...ptg.gt(),
      ...ptg.int(10),
      ...ptg.ne(),
    ],
    formula: '1/2^3&4<5<=6=7>=8>9<>10',
  },
  'unary operators, percent and parentheses': {
    tokens: [
      ...ptg.int(1),
      ...ptg.uminus(),
      ...ptg.int(50),
      ...ptg.percent(),
      ...ptg.uplus(),
      ...ptg.add(),
      ...ptg.paren(),
    ],
    formula: '(-1++50%)',
  },
  'numbers, strings, booleans and errors': {
    tokens: [
      ...ptg.num(0.5),
      ...ptg.num(1e21),
      ...ptg.str('say "hi"'),
      ...ptg.str('日本'),
      ...ptg.bool(true),
      ...ptg.bool(false),
      ...ptg.err(0x07),
      ...ptg.err(0x2a),
      ...ptg.funcVar(336, 8),
    ],
    formula: 'CONCATENATE(0.5,1E+21,"say ""hi""","日本",TRUE,FALSE,#DIV/0!,#N/A)',
    sheetjs: 'CONCATENATE(0.5,1e+21,"say ""hi""","日本",TRUE,FALSE,#DIV/0!,#N/A)',
  },
  'a fixed-argument and a variable-argument function': {
    tokens: [
      ...ptg.area([0, 9, 0, 1], { rowAbsolute: true, columnAbsolute: true }),
      ...ptg.funcVar(4, 1),
      ...ptg.int(2),
      ...ptg.func(27),
    ],
    formula: 'ROUND(SUM($A$1:$B$10),2)',
  },
  'functions without arguments': {
    tokens: [...ptg.func(221), ...ptg.func(19), ...ptg.add(), ...ptg.func(74), ...ptg.add()],
    formula: 'TODAY()+PI()+NOW()',
  },
  'a missing argument': {
    tokens: [...ptg.bool(true), ...ptg.missing(), ...ptg.int(3), ...ptg.funcVar(1, 3)],
    formula: 'IF(TRUE,,3)',
  },
  'an array constant': {
    tokens: [...ptg.array(), ...ptg.funcVar(4, 1)],
    extra: arrayData([
      [1, 'a"b', null],
      [true, { error: 0x07 }, -2.5],
    ]),
    formula: 'SUM({1,"a""b",;TRUE,#DIV/0!,-2.5})',
    sheetjs: null,
  },
  'whole columns and whole rows': {
    tokens: [
      ...ptg.area([0, 0xffff, 0, 1]),
      ...ptg.area([2, 4, 0, 0xff], { rowAbsolute: true }),
      ...ptg.area([0, 0xffff, 3, 3], { columnAbsolute: true }),
      ...ptg.funcVar(4, 3),
    ],
    formula: 'SUM(A:B,$3:$5,$D:$D)',
    sheetjs: null,
  },
  'range, union and intersection operators': {
    tokens: [
      ...ptg.ref(0, 0),
      ...ptg.ref(1, 1),
      ...ptg.range(),
      ...ptg.ref(0, 1),
      ...ptg.ref(2, 2),
      ...ptg.union(),
      ...ptg.paren(),
      ...ptg.isect(),
    ],
    formula: 'A1:B2 (B1,C3)',
  },
  'error references': {
    tokens: [...ptg.refErr(), ...ptg.areaErr(), ...ptg.add()],
    formula: '#REF!+#REF!',
  },
  '3D references to this workbook': {
    tokens: [
      ...ptg.ref3d(XTI.myData, 1, 2),
      ...ptg.area3d(XTI.span, [0, 4, 0, 0], { rowAbsolute: true, columnAbsolute: true }),
      ...ptg.ref3d(XTI.firstSheet, 0, 0),
      ...ptg.funcVar(4, 3),
    ],
    formula: "SUM('My Data'!C2,'Sheet1:Q1'!$A$1:$A$5,Sheet1!A1)",
  },
  'sheet names that need quotes': {
    tokens: [
      ...ptg.ref3d(XTI.cellLike, 0, 0),
      ...ptg.ref3d(XTI.r1c1Like, 0, 0),
      ...ptg.ref3d(XTI.apostrophe, 0, 0),
      ...ptg.ref3d(XTI.quotedSpan, 0, 0),
      ...ptg.ref3d(XTI.plainSpan, 0, 0),
      ...ptg.funcVar(4, 5),
    ],
    formula: "SUM('A1'!A1,'R2C3'!A1,'O''Brien'!A1,'My Data:Q1'!A1,'Q1:A1'!A1)",
    sheetjs: null,
  },
  'deleted sheets and workbook-level references': {
    tokens: [
      ...ptg.ref3d(XTI.deleted, 0, 0),
      ...ptg.area3d(XTI.workbook, [0, 1, 0, 1]),
      ...ptg.refErr3d(XTI.myData),
      ...ptg.areaErr3d(XTI.deleted),
      ...ptg.funcVar(4, 4),
    ],
    formula: "SUM(#REF!,A1:B2,'My Data'!#REF!,#REF!)",
    sheetjs: null,
  },
  'references to another workbook': {
    tokens: [
      ...ptg.ref3d(XTI.external, 0, 0),
      ...ptg.ref3d(XTI.externalSpan, 0, 0),
      ...ptg.nameX(XTI.external, 1),
      ...ptg.funcVar(4, 3),
    ],
    formula: "SUM('[1]Long Name'!A1,'[1]Plan:Long Name'!A1,[1]!Remote)",
    sheetjs: null,
  },
  'defined and built-in names': {
    tokens: [...ptg.name(1), ...ptg.name(2), ...ptg.name(3), ...ptg.funcVar(4, 3)],
    formula: 'SUM(Totals,_xlnm.Print_Area,Local)',
    sheetjs: null,
  },
  'future and add-in functions': {
    tokens: [
      ...ptg.nameX(XTI.addIn, 1),
      ...ptg.ref(0, 0, {}, CLASS.value),
      ...ptg.int(0),
      ...ptg.funcVar(255, 3),
      ...ptg.nameX(XTI.addIn, 2),
      ...ptg.funcVar(255, 1),
      ...ptg.add(),
    ],
    formula: '_xlfn.IFERROR(A1,0)+EDATE()',
    sheetjs: null,
  },
  'a self-referencing NameX token': {
    tokens: [...ptg.nameX(XTI.firstSheet, 1)],
    formula: 'Totals',
    sheetjs: null,
  },
  'attribute tokens': {
    tokens: [
      ...ptg.attr(0x01),
      ...ptg.ref(0, 0, {}, CLASS.value),
      ...ptg.attr(0x02, 7),
      ...ptg.int(1),
      ...ptg.attr(0x08, 3),
      ...ptg.int(2),
      ...ptg.attr(0x04, 1, [...u16(4), ...u16(8)]),
      ...ptg.funcVar(100, 3),
      ...ptg.area([0, 3, 0, 0]),
      ...ptg.attr(0x10),
      ...ptg.add(),
      ...ptg.attr(0x20),
    ],
    formula: 'CHOOSE(A1,1,2)+SUM(A1:A4)',
    sheetjs: null,
  },
  'spaces and line breaks': {
    tokens: [
      ...ptg.space(0x06, 1),
      ...ptg.ref(0, 0, {}, CLASS.value),
      ...ptg.space(0x00, 2),
      ...ptg.ref(0, 1, {}, CLASS.value),
      ...ptg.space(0x01, 1),
      ...ptg.add(),
      ...ptg.space(0x02, 1),
      ...ptg.space(0x04, 1),
      ...ptg.paren(),
      ...ptg.space(0x03, 1),
      ...ptg.space(0x05, 1),
      ...ptg.int(1),
      ...ptg.funcVar(4, 1),
      ...ptg.mul(),
    ],
    formula: ' ( A1\n+  B1 )*SUM\n(1\n)',
    sheetjs: null,
  },
  'memory tokens': {
    tokens: [
      ...ptg.memArea(13),
      ...ptg.ref(0, 0),
      ...ptg.ref(1, 1),
      ...ptg.range(),
      ...ptg.memErr(1),
      ...ptg.memNoMem(1),
      ...ptg.memFunc(1),
      ...ptg.memAreaN(1),
      ...ptg.memNoMemN(1),
      ...ptg.funcVar(4, 1),
      ...ptg.array(),
      ...ptg.funcVar(4, 1),
      ...ptg.add(),
    ],
    extra: [...u16(1), 0, 0, 1, 0, 0, 0, 1, 0, ...arrayData([[7]])],
    formula: 'SUM(A1:B2)+SUM({7})',
    sheetjs: null,
  },
};

const buildCaseWorkbook = () =>
  buildXls({
    globals: linkGlobals(),
    sheets: SHEETS.map((name, index) => ({
      name,
      records:
        index === 0
          ? Object.values(CASES).map(({ tokens, extra }, row) =>
              tokenFormulaRecord(row, 0, value(tokens), { extra })
            )
          : [],
    })),
  });

describe('formula text in parseXls', () => {
  const bytes = buildCaseWorkbook();
  const [sheet] = parseXls(bytes).sheets;
  const sheetjs = XLSX.read(bytes, { type: 'array', cellFormula: true }).Sheets.Sheet1;

  it.each(Object.entries(CASES).map(([name, testCase], row) => [name, testCase, row] as const))(
    'decodes %s',
    (_, { formula, sheetjs: expected }, row) => {
      expect(sheet.data[row][0].formula).toBe(formula);
      if (expected !== null) expect(sheetjs[`A${row + 1}`].f).toBe(expected ?? formula);
    }
  );

  it('keeps the cached value next to the formula text', () => {
    expect(sheet.data[0][0]).toEqual({
      coordinate: 'A1',
      rowIndex: 0,
      columnIndex: 0,
      type: 'number',
      value: 0,
      formula: 'A1*2',
    });
  });

  it('passes the formula text to the SheetJS layer as f', () => {
    const workbook = EB.read(bytes, { type: 'array', cellFormula: true });
    const future = `A${Object.keys(CASES).indexOf('future and add-in functions') + 1}`;
    expect(workbook.Sheets.Sheet1.A1.f).toBe('A1*2');
    expect(workbook.Sheets.Sheet1[future].f).toBe('IFERROR(A1,0)+EDATE()');
    expect(EB.read(bytes, { type: 'array', xlfn: true }).Sheets.Sheet1[future].f).toBe(
      '_xlfn.IFERROR(A1,0)+EDATE()'
    );
    expect(EB.read(bytes, { type: 'array', cellFormula: false }).Sheets.Sheet1.A1.f).toBe(
      undefined
    );
  });
});

const sheetOf = (records: Uint8Array[], globals: Uint8Array[] = []): ParsedSheet =>
  parseXls(buildXls({ globals, sheets: [{ name: 'Sheet1', records }] })).sheets[0];

const formulasOf = (sheet: ParsedSheet) =>
  Object.fromEntries(
    sheet.data
      .flat()
      .filter(cell => cell.type !== 'empty')
      .map(cell => [cell.coordinate, cell.formula])
  );

describe('shared and array formulas', () => {
  it('decodes shared formulas relative to each cell, before and after the definition', () => {
    const sheet = sheetOf([
      tokenFormulaRecord(2, 0, ptg.exp(2, 0)),
      sharedFormulaRecord(
        [1, 3, 0, 1],
        [
          ...ptg.refN(0, 1),
          ...ptg.refN(0xffff, 0xff),
          ...ptg.add(),
          ...ptg.refN(5, 3, { rowAbsolute: true, columnAbsolute: true }),
          ...ptg.add(),
          ...ptg.areaN([0, 1, 0, 0]),
          ...ptg.funcVar(4, 1),
          ...ptg.add(),
        ]
      ),
      tokenFormulaRecord(1, 0, ptg.exp(2, 0)),
      tokenFormulaRecord(3, 1, ptg.exp(2, 0)),
    ]);
    expect(formulasOf(sheet)).toEqual({
      A2: 'B2+IV1+$D$6+SUM(A2:A3)',
      A3: 'B3+IV2+$D$6+SUM(A3:A4)',
      B4: 'C4+A3+$D$6+SUM(B4:B5)',
    });
  });

  it('decodes a shared formula from the file SheetJS reads the same way', () => {
    const bytes = buildXls({
      sheets: [
        {
          name: 'Sheet1',
          records: [
            tokenFormulaRecord(0, 2, ptg.exp(0, 2)),
            sharedFormulaRecord([0, 2, 2, 2], [...ptg.refN(0, 0xfe), ...ptg.int(2), ...ptg.mul()]),
            tokenFormulaRecord(1, 2, ptg.exp(0, 2)),
            tokenFormulaRecord(2, 2, ptg.exp(0, 2)),
          ],
        },
      ],
    });
    const sheetjs = XLSX.read(bytes, { type: 'array', cellFormula: true }).Sheets.Sheet1;
    const ours = formulasOf(parseXls(bytes).sheets[0]);
    expect(ours).toEqual({ C1: 'A1*2', C2: 'A2*2', C3: 'A3*2' });
    for (const [address, formula] of Object.entries(ours)) expect(sheetjs[address].f).toBe(formula);
  });

  it('gives an array formula to its anchor cell only', () => {
    const sheet = sheetOf([
      tokenFormulaRecord(4, 0, ptg.exp(4, 0)),
      arrayFormulaRecord(
        [4, 5, 0, 0],
        [...ptg.area([0, 3, 0, 0], {}, CLASS.array), ...ptg.int(2), ...ptg.mul()]
      ),
      tokenFormulaRecord(5, 0, ptg.exp(4, 0)),
    ]);
    expect(formulasOf(sheet)).toEqual({ A5: 'A1:A4*2', A6: undefined });
  });

  it('keeps cached values when the formula is a data table or has no definition', () => {
    const sheet = sheetOf([
      tokenFormulaRecord(0, 0, ptg.exp(0, 0), { result: formulaResult.number(5) }),
      record(FORMULA_RECORD.TABLE, u16(0), u16(0), [0, 0], u16(0), u16(0), u16(0)),
      tokenFormulaRecord(1, 0, ptg.exp(9, 9), { result: formulaResult.boolean(true) }),
      tokenFormulaRecord(2, 0, ptg.exp(2, 0), { result: formulaResult.string() }),
      sharedFormulaRecord([2, 2, 0, 0], [0x18, 0x19]),
      record(RECORD.STRING, unicodeString('text')),
      tokenFormulaRecord(3, 0, ptg.exp(3, 0)),
      record(FORMULA_RECORD.SHRFMLA, u16(3)),
    ]);
    expect(sheet.data.map(row => [row[0].value, row[0].formula])).toEqual([
      [5, undefined],
      [true, undefined],
      ['text', undefined],
      [0, undefined],
    ]);
  });

  it('ignores a definition record that comes before any formula', () => {
    const sheet = sheetOf([
      sharedFormulaRecord([0, 0, 0, 0], ptg.int(1)),
      tokenFormulaRecord(0, 0, ptg.exp(0, 0)),
    ]);
    expect(sheet.data[0][0].formula).toBeUndefined();
  });
});

describe('formulas parseXls cannot decode', () => {
  const UNDECODABLE: Record<string, { tokens: Bytes; extra?: Bytes; globals?: Uint8Array[] }> = {
    'an unknown token': { tokens: [0x18, 0x01, 0, 0] },
    'a token past 0x7f': { tokens: [0x80] },
    'a PtgExp inside a longer formula': { tokens: [...ptg.int(1), ...ptg.exp(0, 0)] },
    'a data table token': { tokens: [0x02, 0, 0, 0, 0] },
    'an unused classified token': { tokens: [0x30, 0, 0] },
    'a truncated number': { tokens: [0x1f, 0, 0, 0] },
    'a truncated string': { tokens: [0x17, 10, 0, 0x41] },
    'a wide string cut short': { tokens: [0x17, 2, 1, 0x41, 0] },
    'too few operands': { tokens: [...ptg.int(1), ...ptg.add()] },
    'two values left on the stack': { tokens: [...ptg.int(1), ...ptg.int(2)] },
    'an unknown error code': { tokens: ptg.err(0x99) },
    'a number that is not finite': { tokens: [0x1f, 0, 0, 0, 0, 0, 0, 0xf0, 0x7f] },
    'a function index with no name': { tokens: [...ptg.int(1), ...ptg.func(202)] },
    'a fixed function whose argument count is unknown': {
      tokens: [...ptg.int(1), ...ptg.func(4)],
    },
    'a command-equivalent function': { tokens: [0x42, 0, ...u16(0x8001)] },
    'a user-defined function without a name': { tokens: [0x42, 0, ...u16(255)] },
    'a function with too few operands': { tokens: [...ptg.int(1), ...ptg.funcVar(4, 3)] },
    'a defined name that does not exist': { tokens: ptg.name(9) },
    'a reference column past IV': { tokens: [0x44, 0, 0, ...u16(0x4000 | 300)] },
    'a 3D reference without EXTERNSHEET': { tokens: ptg.ref3d(0, 0, 0) },
    'a 3D reference to a missing book': {
      tokens: ptg.ref3d(0, 0, 0),
      globals: [externalSheetRecord([[4, 0, 0]])],
    },
    'a 3D reference to a missing sheet': {
      tokens: ptg.ref3d(0, 0, 0),
      globals: [selfBookRecord(1), externalSheetRecord([[0, 7, 7]])],
    },
    'a NameX to a missing name': {
      tokens: ptg.nameX(0, 3),
      globals: [addInBookRecord(), externalSheetRecord([[0, 0, 0]])],
    },
    'a NameX without EXTERNSHEET': { tokens: ptg.nameX(0, 1) },
    'a NameX to a missing book': {
      tokens: ptg.nameX(0, 1),
      globals: [externalSheetRecord([[3, 0, 0]])],
    },
    'an array without its data': { tokens: ptg.array() },
    'an array with an unknown item': { tokens: ptg.array(), extra: [0, 0, 0, 0x09] },
    'an array string past the record': { tokens: ptg.array(), extra: [0, 0, 0, 0x02, 9, 0, 0] },
    'an array item cut short': { tokens: ptg.array(), extra: [0, 0, 0, 0x01, 0] },
    'a PtgMemArea without its data': { tokens: [...ptg.memArea(0), ...ptg.int(1)] },
    'a cut attribute': { tokens: [...ptg.int(1), 0x19, 0x10] },
    'a cut CHOOSE jump table': { tokens: [...ptg.int(1), ...ptg.attr(0x04, 5)] },
    'a cut function token': { tokens: [0x41, 0] },
    'a cut variable function token': { tokens: [0x42, 1, 0] },
    'a cut name token': { tokens: [0x43, 1] },
    'a cut reference': { tokens: [0x44, 1, 0] },
    'a cut area': { tokens: [0x45, 1, 0] },
    'a cut memory token': { tokens: [0x26, 0] },
    'a cut memory error': { tokens: [0x27, 0] },
    'a cut memory function': { tokens: [0x29] },
    'a cut error reference': { tokens: [0x2a, 0] },
    'a cut error area': { tokens: [0x2b, 0] },
    'a cut NameX': { tokens: [0x39, 0] },
    'a cut 3D reference': { tokens: [0x3a, 0] },
    'a cut 3D area': { tokens: [0x3b, 0] },
    'a cut 3D error reference': { tokens: [0x3c, 0] },
    'a cut 3D error area': { tokens: [0x3d, 0] },
    'a cut boolean': { tokens: [0x1d] },
    'a cut error': { tokens: [0x1c] },
    'a cut integer': { tokens: [0x1e, 0] },
  };

  it.each(Object.entries(UNDECODABLE))('keeps the cached value for %s', (_, testCase) => {
    const sheet = sheetOf(
      [
        tokenFormulaRecord(0, 0, testCase.tokens, {
          result: formulaResult.number(42),
          extra: testCase.extra,
        }),
      ],
      testCase.globals
    );
    expect(sheet.data[0][0]).toEqual({
      coordinate: 'A1',
      rowIndex: 0,
      columnIndex: 0,
      type: 'number',
      value: 42,
    });
  });

  it('keeps the cached value when the token size runs past the record', () => {
    const tokens = ptg.int(1);
    const formula = tokenFormulaRecord(0, 0, tokens, { result: formulaResult.number(3) });
    formula.set(u16(40), 4 + 20);
    const sheet = sheetOf([formula]);
    expect(sheet.data[0][0]).toMatchObject({ value: 3 });
    expect(sheet.data[0][0].formula).toBeUndefined();
  });

  it('keeps the cached value of a FORMULA record without a token size', () => {
    const short = record(RECORD.FORMULA, u16(0), u16(0), u16(15), formulaResult.number(9));
    expect(sheetOf([short]).data[0][0]).toMatchObject({ value: 9 });
  });

  it('skips names, books and links it cannot read without failing the file', () => {
    const sheet = sheetOf(
      [tokenFormulaRecord(0, 0, ptg.name(1)), tokenFormulaRecord(1, 0, ptg.ref3d(0, 0, 0))],
      [
        record(FORMULA_RECORD.NAME, u16(0), [0, 40]),
        record(FORMULA_RECORD.SUPBOOK, u16(3), u16(4), [0]),
        record(FORMULA_RECORD.EXTERNNAME, u16(0)),
        record(FORMULA_RECORD.EXTERNSHEET, u16(4)),
      ]
    );
    expect(sheet.data.map(row => row[0].formula)).toEqual([undefined, undefined]);
  });

  it('never throws on random formula tokens', () => {
    const random = makeRng(0x5eed);
    for (let round = 0; round < 400; round++) {
      const tokens = Array.from({ length: 1 + random.int(24) }, () => random.int(256));
      const extra = Array.from({ length: random.int(12) }, () => random.int(256));
      const bytes = buildXls({
        globals: linkGlobals(),
        sheets: [
          {
            name: 'Sheet1',
            records: [
              tokenFormulaRecord(0, 0, tokens, { extra }),
              sharedFormulaRecord([0, 1, 0, 0], tokens, extra),
              tokenFormulaRecord(1, 0, ptg.exp(0, 0)),
            ],
          },
        ],
      });
      const sheet = parseXls(bytes).sheets[0];
      expect(sheet.data[0][0].value).toBe(0);
    }
  });
});
