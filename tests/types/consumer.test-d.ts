import { describe, expectTypeOf, it } from 'vitest';
import * as library from '../../src';
import {
  ExcelBridge,
  ExcelReader,
  ExcelWriter,
  Workbook,
  objectsToSheet,
  objectsToStreamingSheet,
  detectSpreadsheetFormat,
  createOds,
  createOdsBuffer,
  parseExcel,
  parseOds,
  parseOdsFromFile,
  parseXls,
  parseXlsFromFile,
  parseXlsb,
  parseXlsbFromFile,
  createXlsb,
  createXlsbBuffer,
  sheetToObjects,
} from '../../src';
import type {
  CellStyle,
  CellValue,
  ExcelBridgeError,
  ExcelData,
  ExcelErrorValue,
  ExcelWriterOptions,
  FormulaCell,
  ObjectCellValue,
  OdsWriterOptions,
  ParsedBorder,
  ParsedCell,
  ParsedRow,
  ParsedSheet,
  ParsedWorkbook,
  SheetLayout,
  SheetOptions,
  SpreadsheetFormat,
} from '../../src';

describe('writer input', () => {
  it('accepts literal rows and style records', () => {
    const rows = [['a', 1, true, new Date(), null, { formula: 'A2*2' }]];
    const styles: Record<string, CellStyle> = { '0-0': { bold: true, border: true } };
    new ExcelWriter().createWorkbookBuffer([{ data: rows, styles }]);
  });

  it('keeps the input widening one-way', () => {
    expectTypeOf<string>().toMatchTypeOf<CellValue>();
    expectTypeOf<FormulaCell>().toMatchTypeOf<CellValue>();
    // @ts-expect-error an object without formula, text or error is not a cell
    const bad: CellValue = { result: 1 };
    void bad;
  });

  it('accepts a validation without the removed options field', () => {
    const validation: ExcelData['validations'] = [{ range: 'A1', type: 'custom', formula1: '1' }];
    void validation;
  });
});

describe('ParsedCell is a union on type', () => {
  it('types the value of each variant', () => {
    const check = (cell: ParsedCell) => {
      switch (cell.type) {
        case 'string':
          expectTypeOf(cell.value).toEqualTypeOf<string>();
          break;
        case 'number':
          expectTypeOf(cell.value).toEqualTypeOf<number>();
          break;
        case 'boolean':
          expectTypeOf(cell.value).toEqualTypeOf<boolean>();
          break;
        case 'date':
          expectTypeOf(cell.value).toEqualTypeOf<Date>();
          break;
        case 'error':
          expectTypeOf(cell.value).toMatchTypeOf<string>();
          expectTypeOf<ExcelErrorValue>().toMatchTypeOf<typeof cell.value>();
          break;
        case 'empty':
          expectTypeOf(cell.value).toBeNull();
          break;
        default:
          expectTypeOf(cell).toBeNever();
      }
    };
    void check;
  });

  it('keeps coordinates and the formula on every variant', () => {
    expectTypeOf<ParsedCell['coordinate']>().toBeString();
    expectTypeOf<ParsedCell['rowIndex']>().toBeNumber();
    expectTypeOf<ParsedCell['columnIndex']>().toBeNumber();
    expectTypeOf<ParsedCell['formula']>().toEqualTypeOf<string | undefined>();
  });

  it('rejects a value that does not match its type', () => {
    // @ts-expect-error a number cell holds a number
    const bad: ParsedCell = {
      type: 'number',
      value: 'x',
      coordinate: 'A1',
      rowIndex: 0,
      columnIndex: 0,
    };
    void bad;
  });
});

describe('what the reader returns', () => {
  it('types the rows of a sheet and the sheet list', () => {
    const sheet = new ExcelReader().parseFromBuffer(new Uint8Array()).sheets[0];
    expectTypeOf(sheet).toEqualTypeOf<ParsedSheet>();
    expectTypeOf(sheet.data).toEqualTypeOf<ParsedRow[]>();
    expectTypeOf(ExcelBridge.read).returns.toHaveProperty('sheets');
  });

  it('returns styles that the writer takes back unchanged', () => {
    const sheet = ExcelBridge.read(new Uint8Array()).sheets[0];
    const styles = sheet.styles ?? {};
    const sheetInput: ExcelData = { data: [], styles };
    void sheetInput;
    expectTypeOf(styles['0-0']?.border).toEqualTypeOf<ParsedBorder | undefined>();
    expectTypeOf<ParsedBorder>().toMatchTypeOf<NonNullable<CellStyle['border']>>();
  });

  it('carries the layout of the writer', () => {
    expectTypeOf<ParsedSheet>().toMatchTypeOf<SheetLayout>();
    expectTypeOf<SheetOptions>().toMatchTypeOf<SheetLayout>();
  });
});

describe('Workbook values', () => {
  it('returns cell values, which can be a formula cell', () => {
    const workbook = Workbook.create();
    expectTypeOf(workbook.getCellValue('S', 0, 0)).toEqualTypeOf<CellValue>();
    expectTypeOf(workbook.getSheetData('S')).toEqualTypeOf<CellValue[][]>();
    const value = workbook.getCellValue('S', 0, 0);
    if (typeof value === 'object' && value !== null && !(value instanceof Date)) {
      if (value.formula !== undefined) {
        expectTypeOf(value).toEqualTypeOf<FormulaCell>();
      } else if (value.error !== undefined) {
        expectTypeOf(value.error).toEqualTypeOf<ExcelErrorValue>();
      }
    }
  });
});

describe('removed exports', () => {
  it('no longer exports the low-level helpers', () => {
    expectTypeOf<typeof library>().not.toHaveProperty('StyleManager');
    expectTypeOf<typeof library>().not.toHaveProperty('generateSheetXml');
    expectTypeOf<typeof library>().not.toHaveProperty('generateStylesXml');
    expectTypeOf<typeof library>().not.toHaveProperty('generateColsXml');
    expectTypeOf<typeof library>().not.toHaveProperty('createExcelBlob');
    expectTypeOf<typeof library>().not.toHaveProperty('extractExcelFiles');
    expectTypeOf<typeof library>().not.toHaveProperty('validateExcelStructure');
    expectTypeOf<typeof library>().not.toHaveProperty('CONTENT_TYPES');
    expectTypeOf<typeof library>().not.toHaveProperty('validateRowIndex');
  });

  it('keeps the entry points', () => {
    expectTypeOf<typeof library>().toHaveProperty('ExcelWriter');
    expectTypeOf<typeof library>().toHaveProperty('ExcelReader');
    expectTypeOf<typeof library>().toHaveProperty('Workbook');
    expectTypeOf<typeof library>().toHaveProperty('ExcelBridge');
    expectTypeOf<typeof library>().toHaveProperty('createExcelWorkbookStream');
    expectTypeOf<typeof library>().toHaveProperty('isExcelErrorValue');
  });
});

describe('2.0 object helpers and errors', () => {
  interface Person {
    name: string;
    age: number | null;
  }

  it('types the rows of sheetToObjects by the row type', () => {
    const sheet = {} as ParsedSheet;
    const people = sheetToObjects<Person>(sheet, {
      columns: [
        { key: 'name', header: 'Full name' },
        { key: 'age', parse: value => (typeof value === 'number' ? value : null) },
      ],
    });
    expectTypeOf(people).toEqualTypeOf<Person[]>();
    expectTypeOf(sheetToObjects(sheet)).toEqualTypeOf<Record<string, ObjectCellValue>[]>();
  });

  it('rejects a key that is not in the row type and a parse that returns the wrong type', () => {
    const sheet = {} as ParsedSheet;
    // @ts-expect-error nope is not a key of Person
    sheetToObjects<Person>(sheet, { columns: [{ key: 'nope' }] });
    // @ts-expect-error parse for age must return number | null
    sheetToObjects<Person>(sheet, { columns: [{ key: 'age', parse: () => 'text' }] });
  });

  it('types the columns of objectsToSheet by the row type', () => {
    const rows: Person[] = [{ name: 'Ann', age: 3 }];
    expectTypeOf(
      objectsToSheet(rows, [{ key: 'name' }, { key: 'age', numberFormat: '0' }])
    ).toEqualTypeOf<ExcelData>();
    // @ts-expect-error nope is not a key of Person
    objectsToSheet(rows, [{ key: 'nope' }]);
    // @ts-expect-error a streaming sheet takes no column style
    objectsToStreamingSheet(rows, [{ key: 'age', style: { bold: true } }]);
  });

  it('lets a switch over the code be exhaustive', () => {
    const describeCode = (error: ExcelBridgeError): string => {
      switch (error.code) {
        case 'INVALID_INPUT':
        case 'INVALID_FILE':
        case 'LIMIT_EXCEEDED':
        case 'UNSUPPORTED':
          return error.code;
      }
    };
    expectTypeOf(describeCode).returns.toBeString();
  });
});

describe('legacy .xls reading', () => {
  it('returns the same ParsedWorkbook as parseExcel', () => {
    expectTypeOf(parseXls).returns.toEqualTypeOf<ParsedWorkbook>();
    expectTypeOf(parseXls).returns.toEqualTypeOf(parseExcel(new Uint8Array()));
    expectTypeOf(parseXlsFromFile).returns.toEqualTypeOf<Promise<ParsedWorkbook>>();
    expectTypeOf(parseXls).parameter(1).toEqualTypeOf<Parameters<typeof parseExcel>[1]>();
  });

  it('names the formats detectSpreadsheetFormat can return', () => {
    expectTypeOf(detectSpreadsheetFormat).returns.toEqualTypeOf<SpreadsheetFormat>();
    expectTypeOf<SpreadsheetFormat>().toEqualTypeOf<'xlsx' | 'xlsb' | 'xls' | 'ods' | 'unknown'>();
  });
});

describe('.xlsb reading and writing', () => {
  it('reads into the same ParsedWorkbook as parseExcel', () => {
    expectTypeOf(parseXlsb).returns.toEqualTypeOf<ParsedWorkbook>();
    expectTypeOf(parseXlsbFromFile).returns.toEqualTypeOf<Promise<ParsedWorkbook>>();
    expectTypeOf(parseXlsb).parameter(1).toEqualTypeOf<Parameters<typeof parseExcel>[1]>();
  });

  it('writes the same ExcelData sheets as ExcelWriter', () => {
    expectTypeOf(createXlsbBuffer).parameter(0).toEqualTypeOf<ExcelData[]>();
    expectTypeOf(createXlsbBuffer).returns.toEqualTypeOf<Uint8Array>();
    expectTypeOf(createXlsb).returns.toEqualTypeOf<Blob>();
    expectTypeOf<library.XlsbWriterOptions>().toEqualTypeOf<{
      creator?: string;
      title?: string;
      subject?: string;
    }>();
  });
});

describe('OpenDocument spreadsheets', () => {
  it('reads into the same ParsedWorkbook as parseExcel', () => {
    expectTypeOf(parseOds).returns.toEqualTypeOf<ParsedWorkbook>();
    expectTypeOf(parseOds).parameter(1).toEqualTypeOf<Parameters<typeof parseExcel>[1]>();
    expectTypeOf(parseOdsFromFile).returns.toEqualTypeOf<Promise<ParsedWorkbook>>();
    expectTypeOf(parseOdsFromFile).parameter(0).toEqualTypeOf<Blob>();
  });

  it('writes the same ExcelData the ExcelWriter takes', () => {
    expectTypeOf(createOdsBuffer).parameter(0).toEqualTypeOf<ExcelData[]>();
    expectTypeOf(createOdsBuffer).returns.toEqualTypeOf<Uint8Array>();
    expectTypeOf(createOds).returns.toEqualTypeOf<Blob>();
    expectTypeOf<OdsWriterOptions>().toEqualTypeOf<
      Pick<ExcelWriterOptions, 'creator' | 'title' | 'subject'>
    >();
    expectTypeOf(library.ODS_CONTENT_TYPE).toBeString();
  });
});

describe('notes, tables, protection and rich text', () => {
  it('takes rich text as a cell value and returns its runs on a string cell', () => {
    expectTypeOf<library.RichTextCell>().toMatchTypeOf<CellValue>();
    // @ts-expect-error a rich text cell cannot also be a formula
    const bad: CellValue = { richText: [{ text: 'a' }], formula: 'A1' };
    void bad;
    expectTypeOf<Extract<ParsedCell, { type: 'string' }>['richText']>().toEqualTypeOf<
      library.RichTextRun[] | undefined
    >();
  });

  it('feeds parsed notes, tables and protection back to the helpers', () => {
    const sheet = ExcelBridge.read(new Uint8Array()).sheets[0];
    const notes = (sheet.notes ?? []).map(entry => library.note(entry.cell, entry.text, entry));
    const tables = (sheet.tables ?? []).map(entry => library.table(entry.range, entry));
    const protection = sheet.protection && library.sheetProtection(sheet.protection);
    const input: ExcelData = { data: [], notes, tables, options: { protection } };
    void input;
    expectTypeOf(
      library.workbookProtection
    ).returns.toEqualTypeOf<library.WorkbookProtectionPart>();
  });

  it('types data bars, icon sets and the transform hook', () => {
    const formats: library.ConditionalFormat[] = [
      { type: 'dataBar', range: 'A1:A9', min: { type: 'num', value: 0 } },
      { type: 'iconSet', range: 'A1:A9', iconSet: '3Arrows' },
    ];
    void formats;
    // @ts-expect-error an unknown icon set is rejected
    const unknown: library.IconSetName = '3Moons';
    void unknown;
    new ExcelWriter({ transform: parts => parts.set('a.xml', '<a/>') });
  });
});

describe('streaming extras', () => {
  it('types styled stream rows only when readStreamStyles() is passed', () => {
    const styled = library.streamSheetRows(new Uint8Array(), {
      styles: library.readStreamStyles(),
      rowLayout: true,
    });
    expectTypeOf(styled).toEqualTypeOf<
      AsyncGenerator<library.StreamedRow<library.StyledCell>, void, undefined>
    >();
    const plain = library.streamSheetRows(new Uint8Array(), { rowLayout: true });
    expectTypeOf(plain).toEqualTypeOf<AsyncGenerator<library.StreamedRow, void, undefined>>();
    expectTypeOf<library.StyledCell['style']>().toEqualTypeOf<
      CellStyle<ParsedBorder> | undefined
    >();
    expectTypeOf<library.StreamedRow['height']>().toEqualTypeOf<number | undefined>();
  });

  it('accepts notes, tables and rules on a streaming sheet', () => {
    const sheet: library.StreamingSheetInput = {
      rows: [['a']],
      notes: [library.note('A1', 'n')],
      tables: [library.table('A1:C', { name: 'Open' })],
      rules: library.sheetRules({
        validations: [library.dataValidation.list('A2:A9', ['x'])],
        conditionalFormats: [{ type: 'dataBar', range: 'A2:A9' }],
      }),
    };
    void library.createExcelWorkbookStream([sheet]);
  });
});
