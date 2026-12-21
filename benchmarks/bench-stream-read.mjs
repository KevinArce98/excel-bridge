import {
  createReadStream,
  existsSync,
  mkdtempSync,
  openAsBlob,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const __dirname = dirname(fileURLToPath(import.meta.url));
const distEntry = join(__dirname, '..', 'dist', 'index.mjs');
const self = fileURLToPath(import.meta.url);
const COLS = 10;
const SHEET_PART = 'xl/worksheets/sheet1.xml';
const PARTS_BEFORE_SHEET = ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml'];

const MODES = [
  ['parseExcel', 'written'],
  ['blob', 'written'],
  ['fileStream', 'written'],
  ['fileStream', 'reordered'],
];

if (!existsSync(distEntry)) {
  console.error('dist/ not found. Build first:\n  pnpm run build');
  process.exit(1);
}

const measureChild = async (mode, file) => {
  const { parseExcel, streamSheetRows } = await import(distEntry);
  const started = performance.now();
  let cells = 0;
  if (mode === 'parseExcel') {
    const sheet = parseExcel(readFileSync(file), { maxCells: Infinity }).sheets[0];
    for (const row of sheet.data) cells += row?.length ?? 0;
  } else {
    const input = mode === 'blob' ? await openAsBlob(file) : createReadStream(file);
    for await (const row of streamSheetRows(input)) cells += row.cells.length;
  }
  const ms = performance.now() - started;
  const peakMiB = process.resourceUsage().maxRSS / 1024;
  console.log(JSON.stringify({ ms, cells, peakMiB }));
};

const writeFile = async (rows, file) => {
  const { createExcelWorkbookStream, streamToBuffer } = await import(distEntry);
  function* generate() {
    for (let r = 0; r < rows; r++) {
      yield Array.from({ length: COLS }, (_, c) =>
        c % 2 === 0 ? `Cell ${r}-${c}` : (r * c) % 1000
      );
    }
  }
  writeFileSync(file, await streamToBuffer(createExcelWorkbookStream([{ rows: generate() }])));
};

const zipRecords = bytes => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (view.getUint32(end, true) !== 0x06054b50) end--;
  const count = view.getUint16(end + 10, true);
  const records = [];
  for (let offset = view.getUint32(end + 16, true), index = 0; index < count; index++) {
    const nameBytes = view.getUint16(offset + 28, true);
    const directoryBytes =
      46 + nameBytes + view.getUint16(offset + 30, true) + view.getUint16(offset + 32, true);
    const local = view.getUint32(offset + 42, true);
    const dataStart =
      local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    let dataEnd = dataStart + view.getUint32(offset + 20, true);
    if (view.getUint16(offset + 8, true) & 8) {
      dataEnd += view.getUint32(dataEnd, true) === 0x08074b50 ? 16 : 12;
    }
    records.push({
      name: new TextDecoder().decode(bytes.subarray(offset + 46, offset + 46 + nameBytes)),
      local: bytes.subarray(local, dataEnd),
      directory: bytes.slice(offset, offset + directoryBytes),
    });
    offset += directoryBytes;
  }
  return { records, end: bytes.subarray(end) };
};

const moveBeforeSheet = (source, target) => {
  const { records, end } = zipRecords(readFileSync(source));
  const rank = record => {
    const position = PARTS_BEFORE_SHEET.indexOf(record.name);
    return position >= 0
      ? position - PARTS_BEFORE_SHEET.length
      : record.name === SHEET_PART
        ? 1
        : 0;
  };
  const ordered = [...records].sort((a, b) => rank(a) - rank(b));
  const chunks = [];
  let offset = 0;
  for (const record of ordered) {
    new DataView(record.directory.buffer).setUint32(42, offset, true);
    chunks.push(record.local);
    offset += record.local.length;
  }
  const tail = end.slice();
  new DataView(tail.buffer).setUint32(16, offset, true);
  writeFileSync(target, Buffer.concat([...chunks, ...ordered.map(r => r.directory), tail]));
};

const describeMode = ([mode, order]) =>
  mode === 'parseExcel'
    ? '`parseExcel`'
    : mode === 'blob'
      ? '`streamSheetRows` (Blob)'
      : order === 'written'
        ? '`streamSheetRows` (file stream, sheet before styles)'
        : '`streamSheetRows` (file stream, styles before sheet)';

const main = async () => {
  const sizes = (process.env.ROWS ?? '50000,200000,1000000').split(',').map(Number);
  const work = mkdtempSync(join(tmpdir(), 'excel-bridge-stream-read-'));
  try {
    console.log(
      `\nRead one sheet of ${COLS} columns from a file on disk, Node ${process.version}\n`
    );
    console.log(
      `| Rows | File | ${MODES.map(mode => `${describeMode(mode)} | Peak memory`).join(' | ')} |`
    );
    console.log(`| ---: | ---: | ${MODES.map(() => '---: | ---:').join(' | ')} |`);
    for (const rows of sizes) {
      const files = {
        written: join(work, `${rows}.xlsx`),
        reordered: join(work, `${rows}-styles-first.xlsx`),
      };
      await writeFile(rows, files.written);
      moveBeforeSheet(files.written, files.reordered);
      const cells = MODES.map(([mode, order]) => {
        const child = spawnSync(process.execPath, [self, '--child', mode, files[order]], {
          encoding: 'utf8',
        });
        if (child.status !== 0) return 'fails | –';
        const { ms, peakMiB } = JSON.parse(child.stdout);
        return `${ms.toFixed(0)} ms | ${peakMiB.toFixed(0)} MiB`;
      });
      const mib = (readFileSync(files.written).length / 1024 / 1024).toFixed(1);
      console.log(`| ${rows.toLocaleString('en-US')} | ${mib} MiB | ${cells.join(' | ')} |`);
    }
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
};

if (process.argv[2] === '--child') await measureChild(process.argv[3], process.argv[4]);
else await main();
