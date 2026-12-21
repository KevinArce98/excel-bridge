import { describe, expect, it } from 'vitest';
import {
  ExcelWriter,
  Workbook,
  createExcelWorkbookStream,
  parseExcel as parseExcelWithOptions,
  readNotes,
  readProtection,
  readTables,
  sheetProtection,
  streamToBuffer,
  workbookProtection,
} from '../src';
import type { SheetProtection, WorkbookProtection } from '../src';
import { legacyPasswordHash } from '../src/protection';
import { buildXlsx } from './helpers/xlsx';
import { part } from './helpers/read';

const parseExcel = (input: Parameters<typeof parseExcelWithOptions>[0]) =>
  parseExcelWithOptions(input, {
    notes: readNotes(),
    tables: readTables(),
    protection: readProtection(),
  });

const MODERN_HASH = {
  algorithmName: 'SHA-512',
  hashValue: 'aGFzaA==',
  saltValue: 'c2FsdA==',
  spinCount: 100000,
};

describe('legacy password hash', () => {
  it.each([
    ['password', '83AF'],
    ['secret', 'DAA7'],
    ['test', 'CBEB'],
    ['a', 'CE88'],
    ['Excel Bridge 2024!', 'B76E'],
    ['abcdefghijklmnop', 'C643'],
    ['xxxxxxxxxxxxxxx', 'CE44'],
    ['P@ssw0rd~', 'E8AB'],
  ])('hashes %j to %s, as openpyxl does', (password, hash) => {
    expect(legacyPasswordHash(password)).toBe(hash);
  });

  it('pads short hashes to four digits', () => {
    expect(legacyPasswordHash('')).toBe('CE4B');
    expect(legacyPasswordHash('x'.repeat(255))).toMatch(/^[0-9A-F]{4}$/);
  });
});

describe('sheetProtection()', () => {
  it('writes what Excel writes for a sheet protected with the default options', () => {
    expect(sheetProtection().xml).toBe(
      '\n  <sheetProtection sheet="1" objects="1" scenarios="1"/>'
    );
    expect(sheetProtection({ password: 'secret' })).toEqual({
      kind: 'sheetProtection',
      protection: { passwordHash: 'DAA7' },
      xml: '\n  <sheetProtection password="DAA7" sheet="1" objects="1" scenarios="1"/>',
    });
  });

  it('writes each permission the caller changes, in schema order', () => {
    const part = sheetProtection({
      selectUnlockedCells: false,
      formatCells: true,
      formatColumns: true,
      formatRows: true,
      insertColumns: true,
      insertRows: true,
      insertHyperlinks: true,
      deleteColumns: true,
      deleteRows: true,
      selectLockedCells: false,
      sort: true,
      autoFilter: true,
      pivotTables: true,
      objects: true,
      scenarios: true,
    });

    expect(part.xml).toBe(
      '\n  <sheetProtection sheet="1" formatCells="0" formatColumns="0" formatRows="0" insertColumns="0" insertRows="0" insertHyperlinks="0" deleteColumns="0" deleteRows="0" selectLockedCells="1" sort="0" autoFilter="0" pivotTables="0" selectUnlockedCells="1"/>'
    );
  });

  it('writes nothing for permissions set to their default', () => {
    expect(
      sheetProtection({ formatCells: false, selectLockedCells: true, objects: false }).xml
    ).toBe('\n  <sheetProtection sheet="1" objects="1" scenarios="1"/>');
  });

  it('keeps a stored hash in either form', () => {
    expect(sheetProtection({ passwordHash: 'cbeb' }).xml).toContain('password="CBEB"');
    expect(sheetProtection({ passwordHash: MODERN_HASH }).xml).toBe(
      '\n  <sheetProtection algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000" sheet="1" objects="1" scenarios="1"/>'
    );
  });

  it.each([
    [{ password: '' }, 'password must be 1 to 255 printable ASCII characters'],
    [{ password: 'contraseña' }, 'printable ASCII'],
    [{ password: 'x'.repeat(256) }, 'printable ASCII'],
    [{ password: 5 }, 'printable ASCII'],
    [{ password: 'a', passwordHash: 'CBEB' }, 'takes password or passwordHash, not both'],
    [{ passwordHash: 'XYZ1' }, 'passwordHash "XYZ1" must be 4 hexadecimal digits'],
    [{ passwordHash: { ...MODERN_HASH, spinCount: 1.5 } }, 'whole spinCount'],
    [{ passwordHash: { ...MODERN_HASH, saltValue: '' } }, 'passwordHash needs'],
    [{ passwordHash: null }, 'passwordHash needs'],
    [{ formatCells: 'yes' }, 'Sheet protection formatCells must be true or false'],
    [{ formatCell: true }, 'Unknown sheet protection option "formatCell"'],
  ])('rejects %j', (options, message) => {
    expect(() => sheetProtection(options as unknown as SheetProtection)).toThrow(message);
  });

  it('rejects options that are not an object', () => {
    expect(() => sheetProtection(null as unknown as SheetProtection)).toThrow(
      'Pass sheet protection options as an object'
    );
  });
});

describe('workbookProtection()', () => {
  it('locks the structure by default', () => {
    expect(workbookProtection().xml).toBe('\n  <workbookProtection lockStructure="1"/>');
    expect(workbookProtection({ password: 'test', lockWindows: true })).toEqual({
      kind: 'workbookProtection',
      protection: { passwordHash: 'CBEB', lockWindows: true },
      xml: '\n  <workbookProtection workbookPassword="CBEB" lockStructure="1" lockWindows="1"/>',
    });
    expect(workbookProtection({ lockStructure: false }).xml).toBe('\n  <workbookProtection/>');
  });

  it('writes a stored modern hash with the workbook prefix', () => {
    expect(workbookProtection({ passwordHash: MODERN_HASH }).xml).toBe(
      '\n  <workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="aGFzaA==" workbookSaltValue="c2FsdA==" workbookSpinCount="100000" lockStructure="1"/>'
    );
  });

  it.each([
    [{ lockStructure: 1 }, 'Workbook protection lockStructure must be true or false'],
    [{ structure: true }, 'Unknown workbook protection option "structure"'],
    [{ password: '' }, 'Workbook protection password'],
  ])('rejects %j', (options, message) => {
    expect(() => workbookProtection(options as unknown as WorkbookProtection)).toThrow(message);
  });
});

describe('writing and reading protection', () => {
  const bytes = new ExcelWriter({
    protection: workbookProtection({ password: 'password' }),
  }).createWorkbookBuffer([
    {
      data: [['a']],
      options: {
        autoFilter: { range: 'A1:A1' },
        protection: sheetProtection({ password: 'secret', sort: true, selectLockedCells: false }),
      },
    },
    { data: [['b']] },
  ]);

  it('places workbookProtection after workbookPr and sheetProtection before autoFilter', () => {
    expect(part(bytes, 'xl/workbook.xml')).toContain(
      '<workbookPr defaultThemeVersion="166925"/>\n  <workbookProtection workbookPassword="83AF" lockStructure="1"/>\n  <bookViews>'
    );
    expect(part(bytes, 'xl/worksheets/sheet1.xml')).toContain(
      '</sheetData>\n  <sheetProtection password="DAA7" sheet="1" objects="1" scenarios="1" selectLockedCells="1" sort="0"/>\n  <autoFilter'
    );
    expect(part(bytes, 'xl/worksheets/sheet2.xml')).not.toContain('sheetProtection');
  });

  it('reads both back', () => {
    const parsed = parseExcel(bytes);

    expect(parsed.protection).toEqual({ passwordHash: '83AF' });
    expect(parsed.sheets[0].protection).toEqual({
      passwordHash: 'DAA7',
      selectLockedCells: false,
      sort: true,
    });
    expect(parsed.sheets[1]).not.toHaveProperty('protection');
  });

  it('reads protection written by other tools', () => {
    const sheet = buildXlsx(
      '<sheetData/><sheetProtection algorithmName="SHA-512" hashValue="h" saltValue="s" spinCount="100000" sheet="true" objects="0" formatCells="false" deleteRows="1"/>',
      {},
      {
        workbookProperties:
          '<workbookProtection workbookPassword="ce4" lockStructure="0" lockWindows="true"/>',
      }
    );
    const parsed = parseExcel(sheet);

    expect(parsed.protection).toEqual({
      passwordHash: '0CE4',
      lockStructure: false,
      lockWindows: true,
    });
    expect(parsed.sheets[0].protection).toEqual({
      passwordHash: { algorithmName: 'SHA-512', hashValue: 'h', saltValue: 's', spinCount: 100000 },
      objects: true,
      scenarios: true,
      formatCells: true,
    });
  });

  it.each([
    ['<sheetProtection password="CBEB"/>'],
    ['<sheetProtection sheet="0" password="CBEB"/>'],
  ])('ignores a sheet that is not protected: %s', xml => {
    expect(parseExcel(buildXlsx(`<sheetData/>${xml}`)).sheets[0]).not.toHaveProperty('protection');
  });

  it.each([
    ['<workbookProtection/>'],
    ['<workbookProtection lockStructure="0"/>'],
    ['<workbookProtection workbookPassword="nothex!"/>'],
  ])('ignores a workbook protection that locks nothing: %s', xml => {
    const parsed = parseExcel(buildXlsx('<sheetData/>', {}, { workbookProperties: xml }));

    expect(parsed).not.toHaveProperty('protection');
  });

  it('ignores an incomplete modern hash', () => {
    const parsed = parseExcel(
      buildXlsx(
        '<sheetData/><sheetProtection sheet="1" objects="1" scenarios="1" algorithmName="SHA-512" spinCount="x"/>'
      )
    );

    expect(parsed.sheets[0].protection).toEqual({});
  });

  it('rejects a protection option not made by the helpers', () => {
    expect(() =>
      new ExcelWriter().createWorkbookBuffer([
        { data: [], options: { protection: { sheet: true } as never } },
      ])
    ).toThrow('Create sheetProtection with sheetProtection() from excel-bridge');
    expect(() =>
      new ExcelWriter({ protection: {} as never }).createWorkbookBuffer([{ data: [] }])
    ).toThrow('Create workbookProtection with workbookProtection() from excel-bridge');
  });

  it('writes both with the streaming writer', async () => {
    const streamed = await streamToBuffer(
      createExcelWorkbookStream(
        [
          {
            rows: [['a']],
            autoFilter: { range: 'A1' },
            protection: sheetProtection({ password: 'test' }),
          },
        ],
        { protection: workbookProtection({ lockStructure: true }) }
      )
    );

    expect(part(streamed, 'xl/worksheets/sheet1.xml')).toContain(
      '</sheetData>\n  <sheetProtection password="CBEB" sheet="1" objects="1" scenarios="1"/>\n  <autoFilter'
    );
    expect(parseExcel(streamed).protection).toEqual({});
  });
});

describe('protection in a Workbook', () => {
  const source = () =>
    new ExcelWriter({
      protection: workbookProtection({ password: 'test', lockWindows: true }),
    }).createWorkbookBuffer([
      {
        data: [['a']],
        styles: { '0-0': { locked: false } },
        options: {
          name: 'S',
          protection: sheetProtection({ password: 'secret', insertRows: true }),
        },
      },
    ]);

  it('keeps both through a round trip without knowing the passwords', () => {
    const bytes = Workbook.fromBuffer(source()).toBuffer();

    expect(part(bytes, 'xl/workbook.xml')).toContain(
      '<workbookProtection workbookPassword="CBEB" lockStructure="1" lockWindows="1"/>'
    );
    expect(part(bytes, 'xl/worksheets/sheet1.xml')).toContain(
      '<sheetProtection password="DAA7" sheet="1" objects="1" scenarios="1" insertRows="0"/>'
    );
    expect(parseExcel(bytes).sheets[0].styles?.['0-0']).toMatchObject({ locked: false });
  });

  it('sets, reads and clears protection, storing only the hash', () => {
    const workbook = Workbook.fromBuffer(source());

    expect(workbook.getSheetProtection('S')).toEqual({ passwordHash: 'DAA7', insertRows: true });
    expect(workbook.getWorkbookProtection()).toEqual({ passwordHash: 'CBEB', lockWindows: true });

    workbook.setSheetProtection('S', { password: 'password', sort: true });
    workbook.setWorkbookProtection({ lockStructure: true });
    expect(workbook.getSheetProtection('S')).toEqual({ passwordHash: '83AF', sort: true });
    expect(workbook.getWorkbookProtection()).toEqual({ lockStructure: true });

    workbook.setSheetProtection('S', null);
    workbook.setWorkbookProtection(null);
    expect(workbook.getSheetProtection('S')).toBeUndefined();
    expect(workbook.getWorkbookProtection()).toBeUndefined();
    const parsed = parseExcel(workbook.toBuffer());
    expect(parsed).not.toHaveProperty('protection');
    expect(parsed.sheets[0]).not.toHaveProperty('protection');
    expect(() => workbook.setSheetProtection('S', { password: '' })).toThrow('printable ASCII');
  });

  it('lets toBuffer options replace the stored workbook protection', () => {
    const bytes = Workbook.fromBuffer(source()).toBuffer({
      protection: workbookProtection({ lockStructure: false }),
    });

    expect(part(bytes, 'xl/workbook.xml')).toContain('<workbookProtection/>');
  });

  it('ignores a loaded hash it cannot read', () => {
    const bytes = buildXlsx(
      '<sheetData/><sheetProtection sheet="1" objects="1" scenarios="1" password="ABCDE"/>',
      {},
      { workbookProperties: '<workbookProtection lockStructure="1"/>' }
    );
    const workbook = Workbook.fromBuffer(bytes);

    expect(workbook.getSheetProtection('S')).toEqual({});
    expect(workbook.getWorkbookProtection()).toEqual({});
  });
});
