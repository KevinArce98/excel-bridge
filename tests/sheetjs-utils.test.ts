import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import * as XLSX from '@e965/xlsx';
import * as EB from '../src/sheetjs';
import EBDefault from '../src/sheetjs';
import type { CellObject, WorkSheet } from '../src/sheetjs';
import { canonical, withTimeZone } from './helpers/sheetjs';

const zone = withTimeZone('Asia/Kolkata');
beforeAll(zone.set);
afterAll(zone.restore);

type Utils = typeof EB.utils;
const both = <T>(build: (utils: Utils) => T): [T, T] => [
  build(EB.utils),
  build(XLSX.utils as unknown as Utils),
];
const same = (build: (utils: Utils) => unknown) => {
  const [actual, expected] = both(build);
  expect(canonical(actual)).toEqual(canonical(expected));
};

const AOA = (): unknown[][] => [
  ['Name', 'Qty', 'When', 'Ok', 'Note'],
  ['tea', 2.5, new Date(2024, 0, 15, 9, 30), true, null],
  ['cake', -3, new Date(2023, 11, 31), false, undefined, 'extra'],
  [],
  undefined as unknown as unknown[],
  [null, NaN, Infinity, -Infinity, [7, 'B2*2']],
  [{ t: 's', v: 'object cell', z: '@' }, 0, '', 'line\nbreak', 'a,b "c"'],
];

describe('aoa_to_sheet and sheet_add_aoa', () => {
  it.each([
    {},
    { cellDates: true },
    { dateNF: 'yyyy-mm-dd' },
    { UTC: true },
    { nullError: true },
    { sheetStubs: true },
    { origin: 'C3' },
    { origin: 2 },
    { origin: { r: 1, c: 1 } },
    { cellDates: true, UTC: true, date1904: true },
  ])('builds the same sheet with %j', options => {
    same(utils => utils.aoa_to_sheet(AOA(), { ...options }));
  });

  it('adds rows below the data with origin -1 and keeps number formats', () => {
    same(utils => {
      const sheet = utils.aoa_to_sheet([
        ['a', 1],
        ['b', 2],
      ]);
      sheet.B1.z = '0.00';
      utils.sheet_add_aoa(sheet, [[3, 4]], { origin: 'A1' });
      utils.sheet_add_aoa(sheet, [['next', 5]], { origin: -1 });
      utils.sheet_add_aoa(sheet, [[new Date(2024, 1, 29)]], { origin: 'E9', cellDates: true });
      return sheet;
    });
  });

  it('starts a new sheet at the top when origin is -1', () => {
    expect(EB.utils.sheet_add_aoa({}, [['x']], { origin: -1 })).toEqual({
      A1: { t: 's', v: 'x' },
      '!ref': 'A1',
    });
  });

  it('rejects rows that are not arrays', () => {
    expect(() => EB.utils.aoa_to_sheet(['not a row'] as unknown as unknown[][])).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
  });

  it('leaves the range alone when there is nothing to add', () => {
    same(utils => utils.aoa_to_sheet([[], [undefined]]));
  });
});

const JSON_ROWS = (): Record<string, unknown>[] => [
  { name: 'tea', qty: 2.5, when: new Date(2024, 0, 15, 9, 30), ok: true },
  { name: 'cake', extra: null, nothing: undefined, cell: { t: 'n', v: 9, z: '0.0' } },
  {},
  { qty: NaN, ok: false, name: 'last' },
];

describe('json_to_sheet and sheet_add_json', () => {
  it.each([
    {},
    { header: ['qty', 'name'] },
    { skipHeader: true },
    { cellDates: true },
    { dateNF: 'dd/mm/yyyy' },
    { UTC: true },
    { nullError: true },
    { origin: 'B2' },
    { origin: 3 },
    { origin: { r: 2, c: 1 } },
  ])('builds the same sheet with %j', options => {
    same(utils => utils.json_to_sheet(JSON_ROWS(), { ...options }));
  });

  it('appends and updates rows in an existing sheet', () => {
    same(utils => {
      const sheet = utils.json_to_sheet([{ a: 1, b: new Date(2024, 0, 1) }]);
      sheet.B2.z = 'yyyy-mm-dd';
      sheet.A2.w = 'stale';
      utils.sheet_add_json(sheet, [{ a: 2, b: new Date(2024, 0, 2) }], {
        origin: 'A2',
        skipHeader: true,
      });
      utils.sheet_add_json(sheet, [{ a: 3 }], { origin: -1, skipHeader: true });
      return sheet;
    });
  });

  it('starts at the top for origin -1 on a new sheet', () => {
    same(utils => utils.sheet_add_json(utils.sheet_new(), [{ a: 1 }], { origin: -1 }));
  });

  it('builds an empty sheet from no rows', () => {
    same(utils => utils.json_to_sheet([]));
  });
});

const richSheet = (utils: Utils): WorkSheet => {
  const sheet = utils.aoa_to_sheet([
    ['a', 'a', '', 'a_1', 1.5, null, 'a', true],
    ['x', 1, 'y', new Date(2024, 0, 15), 0.25, null, 'dup', false],
    [],
    ['z', -2, null, new Date(2023, 5, 1, 12), 2, 'last', 'q', true],
    [null, null, null, null, null, null, 'only'],
  ]);
  sheet.B2.z = '#,##0.00';
  sheet.D4.z = 'yyyy-mm-dd hh:mm';
  sheet.E2.z = '0%';
  sheet.F2 = { t: 'e', v: 0 };
  sheet.F4 = { t: 'e', v: 42, w: '#N/A' };
  sheet.C4 = { t: 'z', v: 'stub value' } as unknown as CellObject;
  sheet.C5 = { t: 'z' };
  sheet.H5 = { t: 'd', v: new Date(Date.UTC(2024, 2, 1, 6)) };
  sheet['!cols'] = [undefined as unknown as object, { hidden: true }];
  sheet['!rows'] = [
    undefined as unknown as object,
    undefined as unknown as object,
    { hidden: true },
    { hidden: true },
  ];
  sheet['!ref'] = 'A1:H6';
  return sheet;
};

describe('sheet_to_json', () => {
  it.each([
    {},
    { header: 1 as const },
    { header: 'A' as const },
    { header: ['one', 'two', 'three'] },
    { raw: false },
    { rawNumbers: false },
    { raw: false, rawNumbers: true },
    { defval: '' },
    { defval: null },
    { blankrows: true },
    { header: 1 as const, blankrows: false },
    { range: 1 },
    { range: 'B2:E5' },
    { range: { s: { r: 1, c: 1 }, e: { r: 4, c: 3 } } },
    { skipHidden: true },
    { UTC: true },
    { dateNF: 'yyyy-mm-dd', raw: false },
  ])('returns the same rows with %j', options => {
    same(utils => utils.sheet_to_json(richSheet(utils), { ...options }));
  });

  it('hides __rowNum__ from enumeration', () => {
    const [row] = EB.utils.sheet_to_json<Record<string, unknown>>(
      EB.utils.aoa_to_sheet([['k'], ['v']])
    );
    expect(Object.keys(row)).toEqual(['k']);
    expect((row as { __rowNum__?: number }).__rowNum__).toBe(1);
  });

  it('returns nothing for a sheet without a range', () => {
    expect(EB.utils.sheet_to_json({})).toEqual([]);
    expect(EB.utils.sheet_to_json(null as unknown as WorkSheet)).toEqual([]);
  });

  it('keeps a __proto__ header as an own key', () => {
    const [row] = EB.utils.sheet_to_json<Record<string, unknown>>(
      EB.utils.aoa_to_sheet([
        ['__proto__', 'b'],
        [1, 2],
      ])
    );
    expect(Object.getOwnPropertyDescriptor(row, '__proto__')?.value).toBe(1);
    expect(Object.getPrototypeOf(row)).toBe(Object.prototype);
  });

  it('skips cells with an unknown type', () => {
    const sheet = EB.utils.aoa_to_sheet([['k'], ['v']]);
    sheet.A2 = { t: 'x', v: 'odd' } as unknown as CellObject;
    expect(EB.utils.sheet_to_json(sheet)).toEqual([{ k: 'odd' }]);
  });
});

describe('sheet_to_csv and sheet_to_txt', () => {
  const csvSheet = (utils: Utils): WorkSheet => {
    const sheet = richSheet(utils);
    sheet.A1 = { t: 's', v: 'ID' };
    sheet.B6 = { t: 'n', f: 'SUM(A1,B1)' };
    sheet.C6 = { t: 'n', f: 'A1' };
    sheet.D6 = { t: 'n', f: 'A1:B2', F: 'A1:B2' };
    sheet.E6 = { t: 's', v: 'semi;colon\r"quoted"' };
    sheet['!ref'] = 'A1:H7';
    return sheet;
  };

  it.each([
    {},
    { FS: ';' },
    { FS: '\t', RS: '\r\n' },
    { blankrows: false },
    { strip: true },
    { forceQuotes: true },
    { rawNumbers: true },
    { skipHidden: true },
    { dateNF: 'yyyy-mm-dd' },
  ])('writes the same CSV with %j', options => {
    same(utils => utils.sheet_to_csv(csvSheet(utils), { ...options }));
  });

  it('writes the same tab-separated text', () => {
    same(utils => utils.sheet_to_txt(csvSheet(utils)));
  });

  it('returns an empty string for a sheet without a range', () => {
    expect(EB.utils.sheet_to_csv({})).toBe('');
    expect(EB.utils.sheet_to_csv(null as unknown as WorkSheet)).toBe('');
  });
});

describe('sheet_to_html', () => {
  const htmlSheet = (utils: Utils): WorkSheet => {
    const sheet = richSheet(utils);
    sheet['!merges'] = [utils.decode_range('A1:B1'), utils.decode_range('C4:D5')];
    sheet.A2.l = { Target: 'https://example.com/?a=1&b=2' };
    sheet.B4.l = { Target: '#Sheet2!A1' };
    sheet.G2 = { t: 'n', v: NaN };
    sheet.G4 = { t: 'n', v: Infinity };
    sheet.H4 = { t: 's', v: ' padded ', z: '@' };
    sheet.A5 = { t: 's', v: '<b>', h: '<i>html</i>' };
    return sheet;
  };

  it.each([{}, { id: 'table' }, { editable: true }, { header: '<main>', footer: '</main>' }])(
    'writes the same HTML with %j',
    options => {
      same(utils => utils.sheet_to_html(htmlSheet(utils), { ...options }));
    }
  );

  it('writes an empty table for a sheet without a range', () => {
    same(utils => utils.sheet_to_html({}, { header: '', footer: '' }));
  });
});

describe('sheet_to_formulae', () => {
  it.each([{}, { values: false }])('lists the same commands with %j', options => {
    same(utils => {
      const sheet = utils.aoa_to_sheet([
        ['text', 1, true, null],
        [
          { t: 's', v: 'with w', w: 'shown' },
          { t: 'n', f: 'A1*2', v: 2 },
          { t: 'z' },
          { t: 'e', v: 7 },
        ],
      ]);
      utils.sheet_set_array_formula(sheet, 'A3:B4', 'A1:B2*2');
      utils.sheet_set_array_formula(sheet, { s: { r: 5, c: 0 }, e: { r: 5, c: 0 } }, 'ROW()', true);
      sheet.C3 = { t: 's' };
      sheet.D3 = { t: 'd', v: new Date(Date.UTC(2024, 0, 1)) };
      sheet.D4 = { t: 's', v: 'plain' };
      return utils.sheet_to_formulae(sheet, { ...options });
    });
  });

  it('returns nothing for a sheet without a range', () => {
    expect(EB.utils.sheet_to_formulae({})).toEqual([]);
  });
});

describe('cell addresses', () => {
  it('encodes and decodes like SheetJS', () => {
    for (const column of [0, 1, 25, 26, 27, 701, 702, 16383]) {
      same(utils => [utils.encode_col(column), utils.decode_col(utils.encode_col(column))]);
    }
    for (const address of ['A1', 'Z9', 'AA10', 'XFD1048576', '$B$3', 'b2']) {
      same(utils => [utils.decode_cell(address), utils.split_cell(address)]);
    }
    for (const range of ['A1', 'A1:C3', 'B2:B2', '$A$1:$D$4']) {
      same(utils => {
        const decoded = utils.decode_range(range);
        return [decoded, utils.encode_range(decoded), utils.encode_range(decoded.s, decoded.e)];
      });
    }
    same(utils => [utils.encode_range('A1', 'B2'), utils.encode_range('C3', 'C3')]);
    same(utils => [utils.encode_row(0), utils.decode_row('12'), utils.decode_row('$7')]);
    expect(() => EB.utils.encode_col(-1)).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
  });
});

describe('format_cell', () => {
  it('formats like SheetJS', () => {
    const cells = (): Array<[CellObject | undefined, unknown?, object?]> => [
      [undefined],
      [{ t: 'z' }],
      [{ t: 's', v: 'x', w: 'kept' }],
      [{ t: 'n', v: 0.25, z: '0%' }],
      [{ t: 'n', v: 0.25, z: 10 }],
      [{ t: 'n', v: 1234.5 }],
      [{ t: 'n', v: 1 }, 2],
      [{ t: 'e', v: 7 }],
      [{ t: 'b', v: true }],
      [{ t: 'd', v: new Date(Date.UTC(2024, 0, 15, 12)) }],
      [{ t: 'd', v: new Date(Date.UTC(2024, 0, 15)) }, undefined, { dateNF: 'yyyy-mm-dd' }],
      [{ t: 'd', v: '2024-01-15' }],
      [{ t: 's' }],
    ];
    const [actual, expected] = both(utils =>
      cells().map(([cell, value, options]) =>
        utils.format_cell(cell as CellObject, value, options as undefined)
      )
    );
    expect(actual).toEqual(expected);
    expect(EB.utils.format_cell({ t: 'e', v: 99 })).toBe('99');
  });
});

describe('workbook helpers', () => {
  it('names, rolls and validates sheets like SheetJS', () => {
    same(utils => {
      const workbook = utils.book_new();
      const names = [
        utils.book_append_sheet(workbook, utils.sheet_new()),
        utils.book_append_sheet(workbook, utils.sheet_new()),
        utils.book_append_sheet(workbook, utils.sheet_new(), 'Data'),
        utils.book_append_sheet(workbook, utils.sheet_new(), 'Data', true),
        utils.book_append_sheet(workbook, utils.sheet_new(), 'Data', true),
        utils.book_append_sheet(workbook, utils.sheet_new(), 'Data7', true),
        utils.book_append_sheet(workbook, utils.sheet_new(), 'Data7', true),
      ];
      return { names, workbook };
    });
    same(utils => utils.book_new(utils.aoa_to_sheet([[1]])));
    same(utils => utils.book_new(utils.aoa_to_sheet([[1]]), 'Named'));
    const workbook = EB.utils.book_new(EB.utils.sheet_new(), 'Taken');
    expect(() => EB.utils.book_append_sheet(workbook, {}, 'Taken')).toThrow(/already exists/);
    expect(() => EB.utils.book_append_sheet(workbook, {}, 'Bad/Name')).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
    expect(() => XLSX.utils.book_append_sheet(XLSX.utils.book_new(), {}, 'Bad/Name')).toThrow();
  });

  it('reports a full workbook', () => {
    const workbook = {
      SheetNames: Array.from({ length: 0xffff }, (_, index) => `S${index}`),
      Sheets: {},
    };
    expect(() => EB.utils.book_append_sheet(workbook, {})).toThrow(/Too many worksheets/);
  });

  it('sets sheet visibility like SheetJS', () => {
    same(utils => {
      const workbook = utils.book_new(utils.sheet_new(), 'A');
      utils.book_append_sheet(workbook, utils.sheet_new(), 'B');
      utils.book_set_sheet_visibility(workbook, 'B', utils.consts.SHEET_HIDDEN);
      utils.book_set_sheet_visibility(workbook, 0, utils.consts.SHEET_VERY_HIDDEN);
      utils.book_set_sheet_visibility(workbook, 0, utils.consts.SHEET_VISIBLE);
      return workbook;
    });
    const workbook = EB.utils.book_new(EB.utils.sheet_new(), 'A');
    expect(() => EB.utils.book_set_sheet_visibility(workbook, 'Missing', 1)).toThrow(/Cannot find/);
    expect(() => EB.utils.book_set_sheet_visibility(workbook, 4, 1)).toThrow(/Cannot find/);
    expect(() => EB.utils.book_set_sheet_visibility(workbook, 0, 3)).toThrow(/visibility/);
  });

  it('edits cells like SheetJS', () => {
    same(utils => {
      const sheet = utils.aoa_to_sheet([['a', 1]]);
      utils.cell_set_number_format(utils.sheet_get_cell(sheet, 'B1'), '0.00');
      utils.cell_set_hyperlink(utils.sheet_get_cell(sheet, 'A1'), 'https://example.com', 'Tip');
      utils.cell_set_hyperlink(utils.sheet_get_cell(sheet, 'A1'), 'https://example.org');
      utils.cell_set_internal_link(utils.sheet_get_cell(sheet, { r: 2, c: 2 }), 'Sheet2!A1', 'Go');
      utils.cell_set_hyperlink(utils.sheet_get_cell(sheet, 3, 1), '');
      utils.cell_add_comment(utils.sheet_get_cell(sheet, 4), 'Note');
      utils.cell_add_comment(utils.sheet_get_cell(sheet, 4), 'Second', 'Ada');
      return sheet;
    });
  });

  it('exposes the same constants and aliases', () => {
    expect(EB.utils.consts).toEqual(XLSX.utils.consts);
    expect(EB.utils.sheet_to_row_object_array).toBe(EB.utils.sheet_to_json);
    expect(EB.readFileSync).toBe(EB.readFile);
    expect(EB.writeFileSync).toBe(EB.writeFile);
    expect(EBDefault.utils).toBe(EB.utils);
    expect(EBDefault.SSF).toBe(EB.SSF);
    expect(Object.keys(EBDefault).sort()).toEqual(
      [
        'SSF',
        'read',
        'readFile',
        'readFileSync',
        'set_cptable',
        'set_fs',
        'utils',
        'write',
        'writeFile',
        'writeFileSync',
        'writeFileXLSX',
        'writeXLSX',
      ].sort()
    );
  });
});

describe('SSF', () => {
  it('formats, detects dates and parses date codes like SheetJS', () => {
    const cases: Array<[string | number, unknown, object?]> = [
      ['0.00', 1234.5],
      [14, 45306],
      [14, 45306, { dateNF: 'yyyy-mm-dd' }],
      ['m/d/yy', 45306, { dateNF: 'dd/mm/yyyy' }],
      ['General', new Date(Date.UTC(2024, 0, 15))],
      ['General', new Date(Date.UTC(2024, 0, 15)), { dateNF: 'yyyy' }],
      ['yyyy-mm-dd', new Date(Date.UTC(2024, 0, 15)), { date1904: true }],
      ['@', 'text'],
      ['0', true],
      ['0', undefined],
      ['0', null],
    ];
    for (const [format, value, options] of cases) {
      expect(EB.SSF.format(format, value, options)).toBe(XLSX.SSF.format(format, value, options));
    }
    expect(EB.SSF.format('0', {} as unknown)).toBe('');
    for (const format of [
      'yyyy-mm-dd',
      '0.00',
      'General',
      '[h]:mm',
      '"date"0',
      14,
      2,
      'h:mm AM/PM',
    ]) {
      expect(EB.SSF.is_date(format)).toBe(
        XLSX.SSF.is_date(String(XLSX.SSF.get_table()[format as number] ?? format))
      );
    }
    for (const serial of [0, 1, 59, 60, 61, 45306.75, 2958465]) {
      expect(EB.SSF.parse_date_code(serial)).toEqual(XLSX.SSF.parse_date_code(serial));
    }
    expect(EB.SSF.parse_date_code(0, { date1904: true })).toEqual(
      XLSX.SSF.parse_date_code(0, { date1904: true })
    );
    expect(EB.SSF.parse_date_code(-1)).toBeNull();
  });
});

describe('table_to_sheet and table_to_book', () => {
  const cell = (text: string, tagName = 'TD', colSpan = 1, rowSpan = 1) => ({
    textContent: text,
    tagName,
    colSpan,
    rowSpan,
  });
  const table = {
    rows: [
      { cells: [cell('Name', 'TH'), cell('Total', 'TH', 2)] },
      { cells: [cell('tea'), cell('$1,234.50'), cell('50%')] },
      { cells: [cell('when'), cell('2024-01-15'), cell('TRUE')] },
      { cells: [cell(''), cell('#N/A'), cell('(5)')] },
      { cells: [cell('  '), cell('plain text', 'TD', 1, 2)] },
    ],
  };

  it('types cells the way SheetJS does', () => {
    expect(EB.utils.table_to_sheet(table)).toEqual({
      A1: { t: 's', v: 'Name' },
      B1: { t: 's', v: 'Total' },
      A2: { t: 's', v: 'tea' },
      B2: { t: 'n', v: 1234.5 },
      C2: { t: 'n', v: 0.5 },
      A3: { t: 's', v: 'when' },
      B3: { t: 'n', v: 45306, z: 'm/d/yy' },
      C3: { t: 'b', v: true },
      A4: { t: 'z', v: '' },
      B4: { t: 'e', v: 42, w: '#N/A' },
      C4: { t: 'n', v: -5 },
      A5: { t: 'z', v: '' },
      B5: { t: 's', v: 'plain text' },
      '!ref': 'A1:C5',
      '!merges': [{ s: { r: 0, c: 1 }, e: { r: 0, c: 2 } }],
    });
  });

  it('keeps text with raw, and dates with cellDates and dateNF', () => {
    const raw = EB.utils.table_to_sheet(table, { raw: true });
    expect(raw.B2).toEqual({ t: 's', v: '$1,234.50' });
    const dated = EB.utils.table_to_sheet(table, { cellDates: true, dateNF: 'yyyy-mm-dd' });
    expect(dated.B3).toEqual({ t: 'd', v: new Date(Date.UTC(2024, 0, 15)), z: 'yyyy-mm-dd' });
  });

  it('builds a one-sheet workbook', () => {
    expect(EB.utils.table_to_book(table).SheetNames).toEqual(['Sheet1']);
    expect(EB.utils.table_to_book(table, { sheet: 'Prices' }).SheetNames).toEqual(['Prices']);
    expect(EB.utils.table_to_sheet({ rows: [] })).toEqual({ '!ref': 'A1' });
  });
});
