export const TARGET_SPECIFIER = 'excel-bridge/sheetjs';

export interface ImportRewrite {
  line: number;
  from: string;
}

export interface MigrationWarning {
  line: number;
  message: string;
}

export interface SourceMigration {
  source: string;
  rewrites: ImportRewrite[];
  warnings: MigrationWarning[];
}

const SHEETJS_PACKAGE =
  /^(?:xlsx|@e965\/xlsx)(?:\/(?:xlsx\.m?js|dist\/xlsx\.(?:full|core|mini|zahl)\.min\.js))?$/;
const SHEETJS_CDN =
  /^https:\/\/cdn\.sheetjs\.com\/xlsx-[^/]+\/package\/(?:xlsx\.m?js|dist\/xlsx\.(?:full|core|mini)\.min\.js)$/;
const SPECIFIER =
  /(\bfrom\s*|\bimport\s*\(\s*|\brequire\s*\(\s*|\bimport\s+|\bexport\s+\*\s+from\s*)(['"`])([^'"`\n]+)\2/g;

const UNSUPPORTED_BOOK_TYPE = /\bbookType\s*:\s*['"`]((?!(?:xlsx|xls|biff8|csv)['"`])[\w-]+)['"`]/g;

const WARNINGS: ReadonlyArray<[RegExp, string]> = [
  [
    /\bstream\s*\.\s*(?:to_csv|to_html|to_json|to_xlml|set_readable)\b|\bXLSX\.stream\b/,
    'XLSX.stream is not covered: use createExcelWorkbookStream or sheetToCsv from excel-bridge',
  ],
  [
    /\.s\s*=\s*\{\s*(?:font|fill|border|alignment|numFmt)\b|\bs\s*:\s*\{\s*(?:font|fill|border|alignment|numFmt)\b|\.s\.(?:font|fill|border|alignment|numFmt)\b/,
    'cell styles (.s) are ignored: style cells with ExcelWriter from excel-bridge',
  ],
  [/\bcellStyles\s*:/, 'cellStyles reads !cols and !rows only; cell styles are not read into .s'],
  [
    /\bwriteFile(?:Sync|XLSX)?\s*\([^)\n]*['"`][^'"`\n]*\.(?:xlsb|xlsm|xla|ods|fods|html?|txt|dif|sylk|slk|prn|rtf|dbf|eth|numbers)['"`]/,
    'only .xlsx, .xls and .csv files can be written',
  ],
  [
    /^(?!.*\bwriteFile).*['"`][^'"`\n]*\.(?:xlsb|ods|fods|numbers)['"`]/,
    'only .xlsx, .xls and CSV files can be read; .xlsb, .ods and .numbers are not supported',
  ],
  [/\bCFB\b|\bparse_xlscfb\b|\bparse_zip\b/, 'CFB, parse_xlscfb and parse_zip are not covered'],
  [/\bwriteFileAsync\b/, 'writeFileAsync is not covered: use writeFile'],
  [
    /\bdense\s*:\s*true\b|['"`]!data['"`]/,
    'dense sheets (!data) are not supported; sheets are A1-keyed objects',
  ],
  [/\bcell_add_comment\b|\.c\s*=\s*\[/, 'comments (.c) are not written'],
  [/\bpassword\s*:/, 'encrypted files are not supported'],
  [/\bcodepage\s*:|\bset_cptable\b/, 'codepages are ignored: text is read and written as UTF-8'],
  [
    /\bSSF\s*\.\s*(?:load|load_table|get_table|_table)\b/,
    'SSF.load and the SSF format table are not covered',
  ],
  [/\bsheet_add_dom\b/, 'sheet_add_dom is not covered: use table_to_sheet'],
  [/\bbookVBA\b|\bvbaraw\b/, 'VBA macros are not read or written'],
  [/['"`]!protect['"`]/, 'sheet protection (!protect) is not written'],
  [
    /\bsheet_set_array_formula\b|\.F\s*=[^=]/,
    'array formulas (F) are written as plain formulas on their first cell',
  ],
];

const isSheetJs = (specifier: string): boolean =>
  SHEETJS_PACKAGE.test(specifier) || SHEETJS_CDN.test(specifier);

const lineAt = (source: string, index: number): number => source.slice(0, index).split('\n').length;

export function migrateSource(source: string): SourceMigration {
  const rewrites: ImportRewrite[] = [];
  const migrated = source.replace(
    SPECIFIER,
    (match, prefix: string, quote: string, specifier: string, offset: number) => {
      if (!isSheetJs(specifier)) return match;
      rewrites.push({ line: lineAt(source, offset), from: specifier });
      return `${prefix}${quote}${TARGET_SPECIFIER}${quote}`;
    }
  );
  const warnings: MigrationWarning[] = [];
  if (rewrites.length > 0) {
    source.split('\n').forEach((text, index) => {
      for (const [pattern, message] of WARNINGS) {
        if (pattern.test(text)) warnings.push({ line: index + 1, message });
      }
      for (const [, bookType] of text.matchAll(UNSUPPORTED_BOOK_TYPE)) {
        warnings.push({
          line: index + 1,
          message: `bookType "${bookType}" is not supported: use "xlsx", "xls", "biff8" or "csv"`,
        });
      }
    });
  }
  return { source: migrated, rewrites, warnings };
}

export interface DirectoryEntry {
  name: string;
  isDirectory(): boolean;
  isFile(): boolean;
}

export interface CliFileSystem {
  readFileSync(path: string, encoding: 'utf8'): string;
  writeFileSync(path: string, data: string): void;
  readdirSync(path: string, options: { withFileTypes: true }): DirectoryEntry[];
  statSync(path: string): { isDirectory(): boolean; isFile(): boolean };
  existsSync(path: string): boolean;
}

export interface CliIo {
  fs: CliFileSystem;
  stdout(text: string): void;
  stderr(text: string): void;
}

const SOURCE_FILE = /\.(?:[cm]?[jt]sx?|vue|svelte|astro)$/;
const SKIPPED_DIRECTORIES = new Set(['node_modules', 'dist', 'build', 'coverage', 'out']);

const USAGE = `Usage: excel-bridge migrate-sheetjs [paths...] [--write]

Rewrites imports of SheetJS ('xlsx', 'xlsx/xlsx.mjs', '@e965/xlsx' and the
SheetJS CDN build) to 'excel-bridge/sheetjs' and lists the SheetJS APIs that
the compatibility layer does not cover. Without --write it only reports.

Paths default to the current directory. node_modules, dist, build, coverage,
out and hidden directories are skipped.
`;

const joinPath = (directory: string, name: string): string =>
  directory.endsWith('/') ? `${directory}${name}` : `${directory}/${name}`;

const collectFiles = (fs: CliFileSystem, path: string, files: string[]): void => {
  if (fs.statSync(path).isFile()) {
    files.push(path);
    return;
  }
  for (const entry of fs.readdirSync(path, { withFileTypes: true })) {
    const child = joinPath(path, entry.name);
    if (entry.isDirectory()) {
      if (!entry.name.startsWith('.') && !SKIPPED_DIRECTORIES.has(entry.name)) {
        collectFiles(fs, child, files);
      }
    } else if (entry.isFile() && SOURCE_FILE.test(entry.name)) {
      files.push(child);
    }
  }
};

const plural = (count: number, word: string): string => `${count} ${word}${count === 1 ? '' : 's'}`;

export function runCli(argv: string[], { fs, stdout, stderr }: CliIo): number {
  const [command, ...rest] = argv;
  if (command === undefined || command === '--help' || command === '-h' || command === 'help') {
    stdout(USAGE);
    return command === undefined ? 1 : 0;
  }
  if (command !== 'migrate-sheetjs') {
    stderr(`Unknown command "${command}".\n\n${USAGE}`);
    return 1;
  }
  const unknownFlag = rest.find(argument => argument.startsWith('-') && argument !== '--write');
  if (rest.includes('--help') || rest.includes('-h')) {
    stdout(USAGE);
    return 0;
  }
  if (unknownFlag) {
    stderr(`Unknown option "${unknownFlag}".\n\n${USAGE}`);
    return 1;
  }
  const write = rest.includes('--write');
  const paths = rest.filter(argument => !argument.startsWith('-'));
  const missing = paths.find(path => !fs.existsSync(path));
  if (missing) {
    stderr(`Path not found: ${missing}\n`);
    return 1;
  }

  const files: string[] = [];
  for (const path of paths.length > 0 ? paths : ['.']) collectFiles(fs, path, files);

  let changedFiles = 0;
  let rewriteCount = 0;
  let warningCount = 0;
  for (const file of files) {
    const original = fs.readFileSync(file, 'utf8');
    const { source, rewrites, warnings } = migrateSource(original);
    if (rewrites.length === 0) continue;
    changedFiles++;
    rewriteCount += rewrites.length;
    warningCount += warnings.length;
    const lines = [
      ...rewrites.map(({ line, from }) => ({ line, text: `'${from}' -> '${TARGET_SPECIFIER}'` })),
      ...warnings.map(({ line, message }) => ({ line, text: `warning: ${message}` })),
    ].sort((a, b) => a.line - b.line);
    stdout(`${file}\n${lines.map(({ line, text }) => `  ${line}: ${text}\n`).join('')}`);
    if (write) fs.writeFileSync(file, source);
  }

  if (changedFiles === 0) {
    stdout(`No SheetJS imports found in ${plural(files.length, 'file')}.\n`);
    return 0;
  }
  stdout(
    `\n${plural(changedFiles, 'file')}, ${plural(rewriteCount, 'import')}, ${plural(warningCount, 'warning')}.\n`
  );
  stdout(
    write
      ? 'Imports rewritten. Install excel-bridge, check the warnings above, then remove xlsx.\n'
      : 'Dry run: no file was changed. Run again with --write to rewrite the imports.\n'
  );
  return 0;
}
