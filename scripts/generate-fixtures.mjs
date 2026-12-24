process.env.TZ = 'UTC';

import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const outDir = join(root, 'tests', 'fixtures');
const workDir = mkdtempSync(join(tmpdir(), 'excel-bridge-fixtures-'));

const LEAP_DAY = new Date(Date.UTC(2024, 1, 29));
const FIXED_TIME = new Date(Date.UTC(2024, 0, 1));
const YELLOW = 'FFFF00';

const buildExceljsReport = async ExcelJS => {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'excel-bridge fixtures';
  workbook.created = FIXED_TIME;
  workbook.modified = FIXED_TIME;
  const report = workbook.addWorksheet('Report', { views: [{ state: 'frozen', ySplit: 1 }] });
  report.getColumn(1).width = 14;
  report.getColumn(2).width = 12;
  report.getColumn(3).width = 12;
  for (const [ref, text] of [
    ['A1', 'Region'],
    ['B1', 'Revenue'],
    ['C1', 'Date'],
  ]) {
    report.getCell(ref).value = text;
    report.getCell(ref).font = { bold: true };
    report.getCell(ref).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: `FF${YELLOW}` },
    };
  }
  report.getCell('A3').value = 'North';
  report.getCell('B3').value = 1200.5;
  report.getCell('B3').numFmt = '0.00';
  report.getCell('B3').dataValidation = {
    type: 'whole',
    operator: 'between',
    allowBlank: true,
    formulae: [1, 10000],
  };
  report.getCell('C3').value = LEAP_DAY;
  report.getCell('C3').numFmt = 'yyyy-mm-dd';
  report.getCell('A5').value = 'Total';
  report.getCell('A5').font = { bold: true };
  report.getCell('B5').value = { formula: 'SUM(B1:B4)', result: 1200.5 };
  report.getCell('A7').value = 'Footnote';
  report.mergeCells('A7:C7');
  workbook.addWorksheet('Hidden', { state: 'hidden' }).getCell('A1').value = 'secret';
  return Buffer.from(await workbook.xlsx.writeBuffer());
};

const buildExceljsText = async ExcelJS => {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'excel-bridge fixtures';
  workbook.created = FIXED_TIME;
  workbook.modified = FIXED_TIME;
  const sheet = workbook.addWorksheet('Text');
  const values = [
    {
      richText: [{ text: 'bold ', font: { bold: true } }, { text: ' plain' }],
    },
    '  padded on both sides  ',
    `& < > " '`,
    'line one\nline two',
    '😀 日本語 مرحبا',
    '00123',
    'x'.repeat(300),
    '&#233; &amp;',
  ];
  values.forEach((value, index) => {
    sheet.getCell(`A${index + 1}`).value = value;
  });
  return Buffer.from(await workbook.xlsx.writeBuffer());
};

const buildSheetjsReport = XLSX => {
  const sheet = {
    A1: { t: 's', v: 'Region' },
    B1: { t: 's', v: 'Revenue' },
    C1: { t: 's', v: 'Date' },
    A3: { t: 's', v: 'North' },
    B3: { t: 'n', v: 1200.5, z: '0.00' },
    C3: { t: 'd', v: LEAP_DAY, z: 'yyyy-mm-dd' },
    A5: { t: 's', v: 'Total' },
    B5: { t: 'n', f: 'SUM(B1:B4)', v: 1200.5 },
    A7: { t: 's', v: 'Footnote' },
    '!ref': 'A1:C7',
    '!merges': [XLSX.utils.decode_range('A7:C7')],
    '!cols': [{ wch: 14 }, { wch: 12 }, { wch: 12 }],
  };
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, 'Report');
  XLSX.utils.book_append_sheet(workbook, { A1: { t: 's', v: 'secret' }, '!ref': 'A1' }, 'Hidden');
  workbook.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 1 }] };
  return XLSX.write(workbook, { bookType: 'xlsx', type: 'buffer', cellDates: true });
};

const buildHucreReport = writeXlsx => {
  const bold = { font: { bold: true } };
  const header = {
    font: { bold: true },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: YELLOW } },
  };
  return writeXlsx({
    sheets: [
      {
        name: 'Report',
        columns: [{ width: 14 }, { width: 12 }, { width: 12 }],
        rows: [
          [
            { value: 'Region', style: header },
            { value: 'Revenue', style: header },
            { value: 'Date', style: header },
          ],
          [],
          [
            'North',
            { value: 1200.5, style: { numFmt: '0.00' } },
            { value: LEAP_DAY, style: { numFmt: 'yyyy-mm-dd' } },
          ],
          [],
          [
            { value: 'Total', style: bold },
            { formula: 'SUM(B1:B4)', value: 1200.5 },
          ],
          [],
          ['Footnote'],
        ],
        merges: ['A7:C7'],
        freezePane: { rows: 1 },
      },
      { name: 'Hidden', rows: [['secret']], hidden: true },
    ],
  });
};

const XLS_ERRORS = {
  '#NULL!': 0x00,
  '#DIV/0!': 0x07,
  '#VALUE!': 0x0f,
  '#REF!': 0x17,
  '#NAME?': 0x1d,
  '#NUM!': 0x24,
  '#N/A': 0x2a,
};
const TIMES_TWO_FORMULA = [9, 0, 0x24, 1, 0, 1, 0xc0, 0x1e, 2, 0, 0x05];
const LONG_STRING = `${'Lorem ipsum ñ ✓ '.repeat(250)}end`;

const sheetFromRows = (XLSX, rows) => {
  const sheet = {};
  rows.forEach((row, rowIndex) =>
    row.forEach((value, columnIndex) => {
      if (value === undefined) return;
      const cell =
        typeof value === 'object'
          ? value
          : {
              t: typeof value === 'number' ? 'n' : typeof value === 'boolean' ? 'b' : 's',
              v: value,
            };
      sheet[XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })] = cell;
    })
  );
  const width = Math.max(...rows.map(row => row.length));
  sheet['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: rows.length - 1, c: width - 1 },
  });
  return sheet;
};

const buildSheetjsValuesWorkbook = XLSX => {
  const rows = [
    ['Kind', 'Value'],
    ['integer', 42],
    ['negative', -17],
    ['decimal', 1200.5],
    ['pi', 3.14159265358979],
    ['large', 123456789012],
    ['tiny', 0.000123],
    ['true', true],
    ['false', false],
    ...Object.entries(XLS_ERRORS).map(([text, code]) => [text, { t: 'e', v: code }]),
    ['date', { t: 'n', v: 45351, z: 'yyyy-mm-dd' }],
    ['datetime', { t: 'n', v: 45352.573263888888, z: 'yyyy-mm-dd hh:mm:ss' }],
    ['time', { t: 'n', v: 0.5, z: 'h:mm' }],
    ['built-in date', { t: 'n', v: 36892, z: 'm/d/yy' }],
    ['custom', { t: 'n', v: 1234.5678, z: '#,##0.000 "USD"' }],
    ['percent', { t: 'n', v: 0.25, z: '0.0%' }],
    ['formula', { t: 'n', v: 84, f: 'B2*2', bf: TIMES_TWO_FORMULA }],
    ['unicode', '😀 日本語 مرحبا ñandú'],
    ['multiline', 'line one\nline two'],
    ['padded', '  padded on both sides  '],
    ['Merged'],
  ];
  const values = sheetFromRows(XLSX, rows);
  values['!merges'] = [XLSX.utils.decode_range(`A${rows.length}:C${rows.length}`)];
  values['!cols'] = [{ wch: 22 }, { wch: 14 }, { wch: 10, hidden: true }];
  const strings = sheetFromRows(XLSX, [
    ...Array.from({ length: 400 }, (_, index) => [
      `${index}: ${'ítem ✓ '.repeat(1 + (index % 3))}`,
    ]),
    [LONG_STRING],
  ]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, values, 'Values');
  XLSX.utils.book_append_sheet(workbook, strings, 'Strings');
  XLSX.utils.book_append_sheet(workbook, sheetFromRows(XLSX, [['secret']]), 'Hidden');
  XLSX.utils.book_append_sheet(workbook, sheetFromRows(XLSX, [['very secret']]), 'VeryHidden');
  workbook.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 0 }, { Hidden: 1 }, { Hidden: 2 }] };
  return workbook;
};

const buildSheetjs1904Workbook = XLSX => {
  const workbook = XLSX.utils.book_new();
  const dates = sheetFromRows(XLSX, [
    ['Kind', 'Value'],
    ['date', { t: 'n', v: 43889, z: 'yyyy-mm-dd' }],
    ['datetime', { t: 'n', v: 43889.75, z: 'yyyy-mm-dd hh:mm' }],
    ['first day', { t: 'n', v: 0, z: 'yyyy-mm-dd' }],
    ['number', 1462],
  ]);
  XLSX.utils.book_append_sheet(workbook, dates, 'Dates');
  workbook.Workbook = { WBProps: { date1904: true } };
  return workbook;
};

const sheetjsReading = (XLSX, bytes) => {
  const workbook = XLSX.read(bytes, { type: 'buffer' });
  return {
    date1904: Boolean(workbook.Workbook?.WBProps?.date1904),
    sheets: workbook.SheetNames.map((name, index) => ({
      name,
      hidden: workbook.Workbook?.Sheets?.[index]?.Hidden ?? 0,
      cells: Object.entries(workbook.Sheets[name])
        .filter(([address, cell]) => !address.startsWith('!') && cell.t !== 'z')
        .map(([address, cell]) => [address, cell.t, cell.t === 'e' ? cell.w : cell.v]),
    })),
  };
};

const buildSheetjsXlsFiles = XLSX => {
  const files = {};
  const readings = {};
  for (const [name, workbook] of [
    ['sheetjs-values', buildSheetjsValuesWorkbook(XLSX)],
    ['sheetjs-1904', buildSheetjs1904Workbook(XLSX)],
  ]) {
    const xls = XLSX.write(workbook, { bookType: 'xls', type: 'buffer', bookSST: true });
    files[`${name}.xls`] = xls;
    files[`${name}.xlsx`] = XLSX.write(workbook, {
      bookType: 'xlsx',
      type: 'buffer',
      bookSST: true,
    });
    readings[`${name}.xls`] = sheetjsReading(XLSX, xls);
  }
  files['sheetjs-xls-readings.json'] = `${JSON.stringify(readings)}\n`;
  return files;
};

const PIXEL_PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/eL9GtQAAAABJRU5ErkJggg==',
  'base64'
);

const buildExceljsTemplate = async ExcelJS => {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'excel-bridge fixtures';
  workbook.created = FIXED_TIME;
  workbook.modified = FIXED_TIME;
  const lists = workbook.addWorksheet('Lists');
  ['Hardware', 'Service', 'Licence'].forEach((kind, index) => {
    lists.getCell(`A${index + 1}`).value = kind;
  });
  const sheet = workbook.addWorksheet('Invoice', { views: [{ state: 'frozen', ySplit: 4 }] });
  workbook.views = [{ activeTab: 1 }];
  sheet.columns = [
    { width: 18 },
    { width: 8 },
    { width: 12 },
    { width: 12 },
    { width: 12 },
    { width: 12 },
  ];
  sheet.mergeCells('A1:D1');
  sheet.getCell('A1').value = 'Invoice {{number}}';
  sheet.getCell('A1').font = { bold: true, size: 16 };
  sheet.getCell('A2').value = 'Customer: {{customer}}';
  sheet.addTable({
    name: 'Lines',
    ref: 'A4',
    headerRow: true,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: [{ name: 'Item' }, { name: 'Qty' }, { name: 'Price' }, { name: 'Total' }],
    rows: [['{{lines}}', null, null, { formula: 'B5*C5' }]],
  });
  sheet.getCell('B5').numFmt = '0';
  sheet.getCell('C5').numFmt = '#,##0.00';
  sheet.getCell('D5').numFmt = '#,##0.00';
  sheet.getCell('C5').fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: `FF${YELLOW}` },
  };
  sheet.getRow(5).height = 20;
  sheet.getCell('E5').value = 'per line';
  sheet.mergeCells('E5:F5');
  sheet.getCell('B5').dataValidation = {
    type: 'whole',
    operator: 'greaterThanOrEqual',
    allowBlank: true,
    formulae: [1],
  };
  sheet.getCell('E5').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['Lists!$A$1:$A$3'],
  };
  sheet.addConditionalFormatting({
    ref: 'D5',
    rules: [
      {
        type: 'expression',
        priority: 1,
        formulae: ['$D5>1000'],
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } },
      },
    ],
  });
  sheet.getCell('A7').value = 'Total';
  sheet.getCell('A7').font = { bold: true };
  sheet.getCell('D7').value = { formula: 'SUM(D5:D5)' };
  sheet.getCell('D7').numFmt = '#,##0.00';
  sheet.getCell('D7').note = 'Sum of the lines';
  sheet.getCell('A8').value = 'Tax';
  sheet.getCell('D8').value = { formula: 'D7*0.2' };
  sheet.getCell('A9').value = 'Due';
  sheet.getCell('D9').value = { formula: 'D7+D8' };
  sheet.mergeCells('A11:C11');
  sheet.getCell('A11').value = 'Thank you for your business';
  sheet.getCell('A12').value = { text: 'Go to the total', hyperlink: "#'Invoice'!D7" };
  sheet.getCell('B12').value = { text: 'Website', hyperlink: 'https://example.com/' };
  const logo = workbook.addImage({ buffer: PIXEL_PNG, extension: 'png' });
  sheet.addImage(logo, 'F1:G3');
  sheet.addImage(logo, { tl: { col: 0, row: 13 }, ext: { width: 48, height: 48 } });
  sheet.pageSetup.printArea = 'A1:G16';
  workbook.definedNames.add('Invoice!$D$7', 'InvoiceTotal');
  const summary = workbook.addWorksheet('Summary');
  summary.getCell('A1').value = 'Invoice total';
  summary.getCell('B1').value = { formula: 'Invoice!D7' };
  summary.getCell('A2').value = 'Lines total';
  summary.getCell('B2').value = { formula: 'SUM(Invoice!D5:D5)' };
  summary.getCell('A3').value = 'Line count';
  summary.getCell('B3').value = { formula: 'COUNTA(Invoice!A5:A5)' };
  return Buffer.from(await workbook.xlsx.writeBuffer());
};

const buildHucreChartTemplate = writeXlsx => {
  const header = {
    font: { bold: true },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: YELLOW } },
  };
  return writeXlsx({
    sheets: [
      {
        name: 'Sales',
        columns: [{ width: 14 }, { width: 12 }],
        rows: [
          [
            { value: 'Month', style: header },
            { value: 'Revenue', style: header },
          ],
          ['{{sales}}', { value: null, style: { numFmt: '#,##0.00' } }],
          [],
          [{ value: 'Total', style: { font: { bold: true } } }, { formula: 'SUM(B2:B2)' }],
        ],
        charts: [
          {
            type: 'column',
            title: 'Revenue',
            series: [{ name: 'Revenue', values: 'B2:B2', categories: 'A2:A2' }],
            anchor: { from: { row: 5, col: 0 }, to: { row: 20, col: 6 } },
          },
          {
            type: 'line',
            title: 'Trend',
            series: [{ name: 'Revenue', values: 'B2:B2', categories: 'A2:A2' }],
            anchor: { from: { row: 0, col: 3 }, to: { row: 3, col: 8 } },
          },
        ],
      },
    ],
  });
};

const buildHucreUnmodeled = writeXlsx =>
  writeXlsx({
    sheets: [
      {
        name: 'Data',
        rows: [
          ['Region', 'Q1', 'Q2', 'Q3'],
          ['North', 10, 20, 30],
          ['South', 40, 10, 25],
          ['East', 5, 15, 35],
        ],
        sparklines: [
          { location: 'E2', dataRange: 'Data!B2:D2', type: 'line' },
          { location: 'E3', dataRange: 'Data!B3:D3', type: 'column' },
          { location: 'E4', dataRange: 'Data!B4:D4', type: 'line', markers: true },
        ],
        charts: [
          {
            type: 'column',
            title: 'Q1 by region',
            series: [{ name: 'Q1', values: 'B2:B4', categories: 'A2:A4' }],
            anchor: { from: { row: 6, col: 1 }, to: { row: 20, col: 7 } },
          },
        ],
        textBoxes: [
          { text: 'Reviewed', anchor: { from: { row: 1, col: 8 }, to: { row: 4, col: 11 } } },
        ],
        images: [{ data: PIXEL_PNG, type: 'png', anchor: { from: { row: 22, col: 1 } } }],
      },
      {
        name: 'Pivot',
        rows: [],
        pivotTables: [
          {
            name: 'SalesPivot',
            sourceSheet: 'Data',
            sourceRange: 'A1:D4',
            targetCell: 'A3',
            rows: ['Region'],
            values: [{ field: 'Q1', function: 'sum' }],
          },
        ],
      },
    ],
  });

try {
  writeFileSync(join(workDir, 'package.json'), JSON.stringify({ name: 'fixtures', private: true }));
  execFileSync(
    'npm',
    [
      'install',
      'exceljs@4.4.0',
      'xlsx@0.18.5',
      'hucre@1.2.0',
      '@e965/xlsx@0.20.3',
      '--no-audit',
      '--no-fund',
      '--ignore-scripts',
    ],
    { cwd: workDir, stdio: 'inherit' }
  );

  const require = createRequire(join(workDir, 'index.js'));
  const ExcelJS = require('exceljs');
  const XLSX = require('xlsx');
  const { writeXlsx } = require('hucre');
  const SheetJS = require('@e965/xlsx');

  const files = {
    'exceljs-report.xlsx': await buildExceljsReport(ExcelJS),
    'exceljs-text.xlsx': await buildExceljsText(ExcelJS),
    'sheetjs-report.xlsx': buildSheetjsReport(XLSX),
    'hucre-report.xlsx': await buildHucreReport(writeXlsx),
    ...buildSheetjsXlsFiles(SheetJS),
    'exceljs-template.xlsx': await buildExceljsTemplate(ExcelJS),
    'hucre-chart-template.xlsx': await buildHucreChartTemplate(writeXlsx),
    'hucre-unmodeled.xlsx': await buildHucreUnmodeled(writeXlsx),
  };

  mkdirSync(outDir, { recursive: true });
  for (const [name, bytes] of Object.entries(files)) writeFileSync(join(outDir, name), bytes);
} finally {
  rmSync(workDir, { recursive: true, force: true });
}
