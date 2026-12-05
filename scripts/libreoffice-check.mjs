import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const distEntry = join(root, 'dist', 'index.mjs');

if (!existsSync(distEntry)) {
  console.error('dist/ not found. Build first:\n  pnpm run build');
  process.exit(1);
}

const sofficeCandidates = [
  process.env.SOFFICE,
  'soffice',
  'libreoffice',
  '/Applications/LibreOffice.app/Contents/MacOS/soffice',
].filter(Boolean);

const soffice = sofficeCandidates.find(
  command => spawnSync(command, ['--version'], { encoding: 'utf8' }).status === 0
);

if (!soffice) {
  console.error('LibreOffice not found. Install it or set SOFFICE to the soffice binary.');
  process.exit(1);
}

const { ExcelWriter, dataValidation, hyperlink, parseExcel } = await import(
  pathToFileURL(distEntry).href
);

const failures = [];
const check = (condition, message) => {
  if (!condition) failures.push(message);
};

const header = { bold: true, background: '#1F4E78', color: '#FFFFFF', border: 'thin' };
const workbookBytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Quarterly stock', null, null, null],
      ['Product', 'Units', 'Shipped', 'Link'],
      ['Laptop', 15, new Date(2024, 0, 15), 'Docs'],
      ['Mouse', 5, new Date(2024, 1, 29), 'Mail'],
      ['Total', { formula: 'SUM(B3:B4)', result: 20 }, null, 'Top'],
      ['=not a formula', 1.5, null, null],
    ],
    styles: {
      '0-0': { bold: true, fontSize: 14, align: 'center' },
      '1-0': header,
      '1-1': header,
      '1-2': header,
      '1-3': header,
      '2-2': { numberFormat: 'yyyy-mm-dd' },
      '3-2': { numberFormat: 'yyyy-mm-dd' },
      '4-1': {
        bold: true,
        border: { top: 'double', bottom: { style: 'medium', color: '#22C55E' } },
      },
      '5-1': { numberFormat: '0.00', italic: true },
    },
    mergeCells: ['A1:D1'],
    validations: [dataValidation.wholeNumber('B3:B4', 'between', 0, 1000)],
    conditionalFormats: [
      {
        type: 'cellValue',
        range: 'B3:B4',
        operator: 'lessThan',
        value: 10,
        style: { background: '#FFC7CE', color: '#9C0006' },
      },
    ],
    hyperlinks: [
      hyperlink.url('D3', 'https://example.com/docs'),
      hyperlink.email('D4', 'team@example.com'),
      hyperlink.internal('D5', 'Stock', 'A1'),
    ],
    options: { name: 'Stock', freezePane: { row: 2 }, columnWidths: [20, 10, 14, 10] },
  },
]);

const workDir = mkdtempSync(join(tmpdir(), 'excel-bridge-libreoffice-'));
const inputPath = join(workDir, 'report.xlsx');
const xlsxDir = join(workDir, 'xlsx');
const csvDir = join(workDir, 'csv');
mkdirSync(xlsxDir);
mkdirSync(csvDir);
writeFileSync(inputPath, workbookBytes);

const convert = (target, outDir) => {
  const result = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(workDir, 'profile')).href}`,
      '--headless',
      '--norestore',
      '--convert-to',
      target,
      '--outdir',
      outDir,
      inputPath,
    ],
    { encoding: 'utf8', timeout: 120_000 }
  );
  const outputPath = join(outDir, `report.${target.split(':')[0]}`);
  if (result.status !== 0 || !existsSync(outputPath)) {
    console.error(result.stdout, result.stderr);
    throw new Error(`LibreOffice could not convert the workbook to ${target}`);
  }
  return outputPath;
};

try {
  const csvPath = convert('csv:Text - txt - csv (StarCalc):44,34,76,1', csvDir);
  const csvRows = readFileSync(csvPath, 'utf8')
    .trim()
    .split(/\r?\n/)
    .map(line => line.split(','));
  const expectedCsv = [
    ['Quarterly stock', '', '', ''],
    ['Product', 'Units', 'Shipped', 'Link'],
    ['Laptop', '15', '2024-01-15', 'Docs'],
    ['Mouse', '5', '2024-02-29', 'Mail'],
    ['Total', '20', '', 'Top'],
    ['=not a formula', '1.50', '', ''],
  ];
  check(
    JSON.stringify(csvRows) === JSON.stringify(expectedCsv),
    `CSV export differs:\n${JSON.stringify(csvRows)}\nexpected\n${JSON.stringify(expectedCsv)}`
  );

  const savedPath = convert('xlsx', xlsxDir);
  const [sheet] = parseExcel(readFileSync(savedPath)).sheets;
  const cell = (row, column) => sheet.data[row]?.[column];

  check(sheet.name === 'Stock', `sheet name is ${sheet.name}`);
  check(cell(0, 0)?.value === 'Quarterly stock', 'title cell lost');
  check(cell(2, 1)?.value === 15, 'B3 is not 15');
  check(
    cell(2, 2)?.value instanceof Date &&
      cell(2, 2).value.getTime() === new Date(2024, 0, 15).getTime(),
    `C3 is ${cell(2, 2)?.value}, not 2024-01-15`
  );
  check(cell(4, 1)?.formula === 'SUM(B3:B4)', `B5 formula is ${cell(4, 1)?.formula}`);
  check(cell(4, 1)?.value === 20, `B5 value is ${cell(4, 1)?.value}`);
  check(cell(5, 0)?.type === 'string' && cell(5, 0)?.value === '=not a formula', 'A6 is not text');
  check(sheet.mergeCells.includes('A1:D1'), `merges are ${JSON.stringify(sheet.mergeCells)}`);
  check(sheet.freezePane?.row === 2, `freeze pane is ${JSON.stringify(sheet.freezePane)}`);
  check(sheet.styles['1-0']?.bold === true, 'header is not bold');
  check(sheet.styles['1-0']?.background?.toUpperCase().endsWith('1F4E78'), 'header fill lost');
  check(Boolean(sheet.styles['4-1']?.border), 'B5 border lost');
  check(sheet.validations.length === 1, `validations: ${JSON.stringify(sheet.validations)}`);
  check(
    sheet.conditionalFormats.length === 1,
    `conditional formats: ${JSON.stringify(sheet.conditionalFormats)}`
  );
  check(
    sheet.hyperlinks.some(link => link.url === 'https://example.com/docs'),
    `hyperlinks: ${JSON.stringify(sheet.hyperlinks)}`
  );
} finally {
  rmSync(workDir, { recursive: true, force: true });
}

if (failures.length) {
  console.error(`LibreOffice check failed:\n  ${failures.join('\n  ')}`);
  process.exit(1);
}

console.log(
  'LibreOffice opened the workbook, exported the expected CSV and saved an xlsx excel-bridge reads back'
);
