import { existsSync, mkdtempSync, openAsBlob, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const __dirname = dirname(fileURLToPath(import.meta.url));
const distEntry = join(__dirname, '..', 'dist', 'index.mjs');
const self = fileURLToPath(import.meta.url);
const COLS = 10;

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
    for await (const row of streamSheetRows(await openAsBlob(file))) cells += row.cells.length;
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

const main = async () => {
  const sizes = (process.env.ROWS ?? '50000,200000,1000000').split(',').map(Number);
  const work = mkdtempSync(join(tmpdir(), 'excel-bridge-stream-read-'));
  try {
    console.log(
      `\nRead one sheet of ${COLS} columns from a file on disk, Node ${process.version}\n`
    );
    console.log('| Rows | File | parseExcel | Peak memory | streamSheetRows | Peak memory |');
    console.log('| ---: | ---: | ---: | ---: | ---: | ---: |');
    for (const rows of sizes) {
      const file = join(work, `${rows}.xlsx`);
      await writeFile(rows, file);
      const cells = ['parseExcel', 'streamSheetRows'].map(mode => {
        const child = spawnSync(process.execPath, [self, '--child', mode, file], {
          encoding: 'utf8',
        });
        if (child.status !== 0) return 'fails | –';
        const { ms, peakMiB } = JSON.parse(child.stdout);
        return `${ms.toFixed(0)} ms | ${peakMiB.toFixed(0)} MiB`;
      });
      const mib = (readFileSync(file).length / 1024 / 1024).toFixed(1);
      console.log(`| ${rows.toLocaleString('en-US')} | ${mib} MiB | ${cells.join(' | ')} |`);
    }
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
};

if (process.argv[2] === '--child') await measureChild(process.argv[3], process.argv[4]);
else await main();
