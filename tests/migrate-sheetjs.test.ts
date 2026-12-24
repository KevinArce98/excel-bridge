import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'node:fs';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { migrateSource, runCli } from '../src/cli/migrate-sheetjs';
import type { CliFileSystem } from '../src/cli/migrate-sheetjs';

describe('migrateSource', () => {
  it('rewrites every SheetJS import form', () => {
    const source = [
      "import * as XLSX from 'xlsx';",
      'import XLSX2 from "xlsx/xlsx.mjs";',
      "import { read, utils } from '@e965/xlsx';",
      "import type { WorkBook } from 'xlsx';",
      "const X = require('xlsx');",
      'const Y = require("xlsx/dist/xlsx.full.min.js");',
      "const Z = await import('https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs');",
      "export * from '@e965/xlsx/xlsx.mjs';",
      "import 'xlsx';",
      "import other from 'xlsx-js-style';",
      "import fs from 'fs';",
      'const template = `${a}`;',
    ].join('\n');

    const { source: migrated, rewrites, warnings } = migrateSource(source);

    expect(migrated.split('\n')).toEqual([
      "import * as XLSX from 'excel-bridge/sheetjs';",
      'import XLSX2 from "excel-bridge/sheetjs";',
      "import { read, utils } from 'excel-bridge/sheetjs';",
      "import type { WorkBook } from 'excel-bridge/sheetjs';",
      "const X = require('excel-bridge/sheetjs');",
      'const Y = require("excel-bridge/sheetjs");',
      "const Z = await import('excel-bridge/sheetjs');",
      "export * from 'excel-bridge/sheetjs';",
      "import 'excel-bridge/sheetjs';",
      "import other from 'xlsx-js-style';",
      "import fs from 'fs';",
      'const template = `${a}`;',
    ]);
    expect(rewrites.map(rewrite => rewrite.line)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9]);
    expect(rewrites[6].from).toBe('https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs');
    expect(warnings).toEqual([]);
  });

  it('leaves files without SheetJS alone and does not warn there', () => {
    const source = "import { stream } from 'other';\nstream.to_csv(sheet);\n";
    expect(migrateSource(source)).toEqual({ source, rewrites: [], warnings: [] });
  });

  it('warns about the APIs the compatibility layer does not cover', () => {
    const source = [
      "import * as XLSX from 'xlsx';",
      'XLSX.stream.to_csv(sheet);',
      'cell.s = { font: { bold: true } };',
      "const style = { s: { fill: { fgColor: { rgb: 'FF0000' } } } };",
      'console.log(cell.s.font);',
      'const merge = { s: { r: 0, c: 0 }, e: { r: 1, c: 1 } };',
      'XLSX.read(data, { cellStyles: true });',
      "XLSX.writeFile(wb, 'out.xlsb');",
      "XLSX.readFile('legacy.xlsb');",
      'XLSX.CFB.read(data);',
      'XLSX.writeFileAsync(name, wb, () => {});',
      'XLSX.utils.aoa_to_sheet(rows, { dense: true });',
      "XLSX.utils.cell_add_comment(cell, 'note');",
      "XLSX.read(data, { password: 'secret' });",
      'XLSX.set_cptable(cptable);',
      "XLSX.SSF.load('0.0', 164);",
      'XLSX.utils.sheet_add_dom(ws, table);',
      'XLSX.read(data, { bookVBA: true });',
      "ws['!protect'] = { password: 'x' };",
      "XLSX.utils.sheet_set_array_formula(ws, 'A1:A2', 'B1:B2');",
      "XLSX.write(wb, { bookType: 'ods', type: 'buffer' });",
      "XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' });",
      "XLSX.write(wb, { bookType: 'csv', type: 'string' });",
      "XLSX.write(wb, { bookType: 'xls', type: 'buffer' });",
      "XLSX.write(wb, { bookType: 'biff8', type: 'buffer' });",
      "XLSX.writeFile(wb, 'legacy.xls');",
      "XLSX.readFile('legacy.xls');",
    ].join('\n');

    const lines = migrateSource(source).warnings.map(warning => warning.line);

    expect(lines).toEqual([
      2, 3, 4, 5, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 19, 20, 21,
    ]);
    const messages = migrateSource(source)
      .warnings.map(warning => warning.message)
      .join('\n');
    expect(messages).toContain('XLSX.stream is not covered');
    expect(messages).toContain('bookType "ods" is not supported');
    expect(messages).toContain('only .xlsx, .xls and .csv files can be written');
    expect(messages).toContain('.xlsb, .ods and .numbers are not supported');
  });
});

describe('excel-bridge migrate-sheetjs', () => {
  let directory = '';
  let output = '';
  let errors = '';
  const io = () => ({
    fs: fs as unknown as CliFileSystem,
    stdout: (text: string) => {
      output += text;
    },
    stderr: (text: string) => {
      errors += text;
    },
  });
  const file = (path: string, content: string) => {
    const full = join(directory, path);
    mkdirSync(join(full, '..'), { recursive: true });
    writeFileSync(full, content);
    return full;
  };

  beforeEach(() => {
    directory = mkdtempSync(join(tmpdir(), 'excel-bridge-cli-'));
    output = '';
    errors = '';
  });
  afterEach(() => rmSync(directory, { recursive: true, force: true }));

  it('reports the rewrites without changing files by default', () => {
    const app = file('src/app.ts', "import * as XLSX from 'xlsx';\nXLSX.stream.to_csv(ws);\n");
    file('src/other.js', "const fs = require('fs');\n");
    file('node_modules/xlsx/index.js', "require('xlsx');\n");
    file('.cache/x.js', "require('xlsx');\n");
    file('dist/out.js', "require('xlsx');\n");
    file('notes.md', "import 'xlsx'\n");

    expect(runCli(['migrate-sheetjs', directory], io())).toBe(0);

    expect(readFileSync(app, 'utf8')).toContain("from 'xlsx'");
    expect(output).toContain(
      `${directory}/src/app.ts\n  1: 'xlsx' -> 'excel-bridge/sheetjs'\n  2: warning: XLSX.stream`
    );
    expect(output).toContain('1 file, 1 import, 1 warning.');
    expect(output).toContain('Dry run');
    expect(output).not.toContain('node_modules');
    expect(errors).toBe('');
  });

  it('rewrites the files with --write', () => {
    const app = file('app.mjs', "import XLSX from 'xlsx';\nimport { utils } from '@e965/xlsx';\n");
    const page = file('page.vue', "<script setup>\nimport * as XLSX from 'xlsx'\n</script>\n");

    expect(runCli(['migrate-sheetjs', '--write', app, page], io())).toBe(0);

    expect(readFileSync(app, 'utf8')).toBe(
      "import XLSX from 'excel-bridge/sheetjs';\nimport { utils } from 'excel-bridge/sheetjs';\n"
    );
    expect(readFileSync(page, 'utf8')).toContain("from 'excel-bridge/sheetjs'");
    expect(output).toContain('2 files, 3 imports, 0 warnings.');
    expect(output).toContain('Imports rewritten');
  });

  it('scans the current directory when no path is given', () => {
    const cwd = vi.spyOn(process, 'cwd').mockReturnValue(directory);
    const statSync = vi.fn((path: string) => fs.statSync(path === '.' ? directory : path));
    const readdirSync = vi.fn((path: string, options: { withFileTypes: true }) =>
      fs.readdirSync(path === '.' ? directory : path.replace(/^\.\//, `${directory}/`), options)
    );
    const readFile = vi.fn((path: string) =>
      fs.readFileSync(path.replace(/^\.\//, `${directory}/`), 'utf8')
    );
    file('a.ts', 'export const a = 1;\n');
    const custom = { ...io(), fs: { ...io().fs, statSync, readdirSync, readFileSync: readFile } };

    expect(runCli(['migrate-sheetjs'], custom)).toBe(0);

    expect(output).toBe('No SheetJS imports found in 1 file.\n');
    cwd.mockRestore();
  });

  it('prints help and rejects unknown commands, options and paths', () => {
    expect(runCli([], io())).toBe(1);
    expect(output).toContain('Usage: excel-bridge migrate-sheetjs');
    output = '';
    expect(runCli(['--help'], io())).toBe(0);
    expect(runCli(['help'], io())).toBe(0);
    expect(runCli(['migrate-sheetjs', '-h'], io())).toBe(0);
    expect(output.match(/Usage/g)).toHaveLength(3);
    expect(runCli(['convert'], io())).toBe(1);
    expect(errors).toContain('Unknown command "convert"');
    expect(runCli(['migrate-sheetjs', '--dry'], io())).toBe(1);
    expect(errors).toContain('Unknown option "--dry"');
    expect(runCli(['migrate-sheetjs', join(directory, 'missing')], io())).toBe(1);
    expect(errors).toContain('Path not found');
  });

  it('runs as the excel-bridge bin', async () => {
    file('bin-test.ts', "import * as XLSX from 'xlsx';\n");
    const write = vi.spyOn(process.stdout, 'write').mockImplementation(() => true);
    const argv = process.argv;
    process.argv = ['node', 'excel-bridge', 'migrate-sheetjs', directory];
    try {
      await import('../src/cli/index');
      expect(String(write.mock.calls.map(call => call[0]).join(''))).toContain(
        "'xlsx' -> 'excel-bridge/sheetjs'"
      );
      expect(process.exitCode).toBe(0);
    } finally {
      process.argv = argv;
      process.exitCode = undefined;
      write.mockRestore();
    }
  });
});
