import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { build } from 'esbuild';

const entry = fileURLToPath(new URL('../src/index.ts', import.meta.url));

const bundledInputs = async (names: string): Promise<string[]> => {
  const result = await build({
    stdin: {
      contents: `export { ${names} } from ${JSON.stringify(entry)};`,
      loader: 'ts',
      resolveDir: dirname(entry),
    },
    bundle: true,
    minify: true,
    platform: 'browser',
    format: 'esm',
    write: false,
    metafile: true,
    logLevel: 'silent',
  });
  const [output] = Object.values(result.metafile.outputs);

  return Object.entries(output.inputs)
    .filter(([, input]) => input.bytesInOutput > 0)
    .map(([path]) => path);
};

describe('Tree-shaking', () => {
  it.each(['ExcelWriter', 'createExcelWorkbookStream', 'hyperlink'])(
    '%s leaves the reader out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.length).toBeGreaterThan(0);
      expect(inputs.filter(path => /src\/reader\//.test(path))).toEqual([]);
    }
  );

  it.each(['ExcelWriter', 'createExcelWorkbookStream'])(
    '%s leaves sheetView, pageSetup, definedNames, image, note, table, sheetRules and protection out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(
        inputs.filter(path => /src\/(setup|images|notes|tables|protection|rules)\//.test(path))
      ).toEqual([]);
    }
  );

  it('createExcelWorkbookStream leaves the validation and conditional format writers out until sheetRules is used', async () => {
    const plain = await bundledInputs('createExcelWorkbookStream');
    const withRules = await bundledInputs('createExcelWorkbookStream, sheetRules');

    expect(plain.filter(path => /core\/sqref/.test(path))).toEqual([]);
    expect(withRules.some(path => /core\/sqref/.test(path))).toBe(true);
  });

  it('streamSheetRows leaves the style decoder out until readStreamStyles is used', async () => {
    const plain = await bundledInputs('streamSheetRows');
    const styled = await bundledInputs('streamSheetRows, readStreamStyles');
    const styleModules = (inputs: string[]) =>
      inputs.filter(path => /src\/reader\/(styles|stream-styles|colors)\.ts/.test(path));

    expect(styleModules(plain)).toEqual([]);
    expect(styleModules(styled)).toHaveLength(3);
  });

  it.each(['note', 'table', 'sheetProtection', 'workbookProtection'])(
    '%s leaves the writer and the reader out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(
        inputs.filter(path => /src\/(writer|reader)\/|core\/xml-templates/.test(path))
      ).toEqual([]);
    }
  );

  it('ExcelReader leaves the writer side out of the bundle', async () => {
    const inputs = await bundledInputs('ExcelReader');

    expect(inputs.some(path => path.includes('src/reader/'))).toBe(true);
    expect(
      inputs.filter(path => /src\/(writer\/|core\/(hyperlinks|cell-ref|xml-templates))/.test(path))
    ).toEqual([]);
  });

  it.each(['ExcelWriter', 'createExcelWorkbookStream', 'ExcelReader', 'Workbook', 'hyperlink'])(
    '%s leaves the object helpers and the delivery helpers out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.filter(path => /src\/(objects|delivery)\//.test(path))).toEqual([]);
    }
  );

  it.each(['parseXls', 'parseXlsFromFile'])(
    '%s needs neither the .xlsx reader, the writer nor the ZIP code',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.some(path => path.includes('src/xls/'))).toBe(true);
      expect(
        inputs.filter(path =>
          /src\/(reader|writer|workbook)\/|core\/(zip-manager|xml-templates|style-manager)|src\/zip\//.test(
            path
          )
        )
      ).toEqual([]);
    }
  );

  it.each(['parseOds', 'parseOdsFromFile'])(
    '%s needs neither the .xlsx reader nor any writer',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.some(path => path.endsWith('src/ods/read.ts'))).toBe(true);
      expect(
        inputs.filter(path =>
          /src\/(reader\/(?!xml)|writer|workbook|xls)|src\/ods\/write|core\/(xml-templates|style-manager)/.test(
            path
          )
        )
      ).toEqual([]);
    }
  );

  it.each(['createOdsBuffer', 'createOds'])(
    '%s needs neither the reader nor the .xlsx writer',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.some(path => path.endsWith('src/ods/write.ts'))).toBe(true);
      expect(
        inputs.filter(path =>
          /src\/(reader|writer|workbook|xls|notes)\/|src\/ods\/read|core\/(xml-templates|style-manager|zip-manager|drawings)/.test(
            path
          )
        )
      ).toEqual([]);
    }
  );

  it.each([
    'ExcelReader',
    'ExcelWriter',
    'Workbook',
    'streamSheetRows',
    'parseXls',
    'detectSpreadsheetFormat',
  ])('%s leaves the OpenDocument code out of the bundle', async name => {
    const inputs = await bundledInputs(name);

    expect(inputs.filter(path => path.includes('src/ods/'))).toEqual([]);
  });

  it('detectSpreadsheetFormat leaves the .xls parser out of the bundle', async () => {
    const inputs = await bundledInputs('detectSpreadsheetFormat');

    expect(inputs.filter(path => /src\/xls\/(index|cfb|strings)/.test(path))).toEqual([]);
  });

  it.each(['ExcelReader', 'parseExcel', 'streamSheetRows'])(
    '%s leaves the notes, tables and protection readers out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(
        inputs.filter(path =>
          /src\/(reader\/(notes|tables|protection)|core\/protection)/.test(path)
        )
      ).toEqual([]);
    }
  );

  it.each([
    ['readNotes', 'src/reader/notes'],
    ['readTables', 'src/reader/tables'],
    ['readProtection', 'src/reader/protection'],
  ])('%s carries its own reader', async (name, path) => {
    const inputs = await bundledInputs(name);

    expect(inputs.some(input => input.includes(path))).toBe(true);
    expect(inputs.some(input => input.includes('src/reader/index'))).toBe(false);
  });

  it.each(['ExcelReader', 'Workbook', 'ExcelWriter', 'streamSheetRows'])(
    '%s leaves the .xls reader out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.filter(path => path.includes('src/xls/'))).toEqual([]);
    }
  );

  it.each(['parseXlsb', 'parseXlsbFromFile'])(
    '%s needs neither the XML reader, the .xls reader nor a writer',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.some(path => path.includes('src/xlsb/read'))).toBe(true);
      expect(
        inputs.filter(path =>
          /src\/(reader|writer|workbook|xls)\/|src\/xlsb\/(write|styles|bytes)|core\/(xml-templates|style-manager)/.test(
            path
          )
        )
      ).toEqual([]);
    }
  );

  it.each(['createXlsbBuffer', 'createXlsb'])(
    '%s leaves the readers, ExcelWriter and the XML templates out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.some(path => path.includes('src/xlsb/write'))).toBe(true);
      expect(
        inputs.filter(path =>
          /src\/(reader|writer|workbook|xls)\/|src\/xlsb\/read|core\/(xml-templates|zip-manager)/.test(
            path
          )
        )
      ).toEqual([]);
    }
  );

  it.each(['ExcelReader', 'Workbook', 'ExcelWriter', 'streamSheetRows', 'parseXls'])(
    '%s leaves the .xlsb reader and writer out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.filter(path => path.includes('src/xlsb/'))).toEqual([]);
    }
  );

  it('detectSpreadsheetFormat leaves the .xlsb parser and writer out of the bundle', async () => {
    const inputs = await bundledInputs('detectSpreadsheetFormat');

    expect(inputs.filter(path => /src\/xlsb\/(read|write|styles|bytes)/.test(path))).toEqual([]);
  });

  it('sheetToObjects needs neither the writer nor the XML parser', async () => {
    const inputs = await bundledInputs('sheetToObjects');

    expect(inputs.some(path => path.includes('src/objects/read'))).toBe(true);
    expect(inputs.filter(path => /src\/(reader|writer)\/|core\/xml-templates/.test(path))).toEqual(
      []
    );
  });

  it.each([
    'objectsToSheet',
    'objectsToStreamingSheet',
    'downloadXlsx',
    'xlsxResponse',
    'toReadableStream',
  ])('%s leaves the reader out of the bundle', async name => {
    const inputs = await bundledInputs(name);

    expect(inputs.length).toBeGreaterThan(0);
    expect(inputs.filter(path => /src\/reader\//.test(path))).toEqual([]);
  });

  it.each([
    ['tanStackTableToSheet', 'tanstack'],
    ['agGridToSheet', 'ag-grid'],
    ['muiDataGridToSheet', 'mui'],
  ])('%s leaves the reader, the writer and the other grid adapters out', async (name, file) => {
    const inputs = await bundledInputs(name);

    expect(inputs.some(path => path.endsWith(`src/grid/${file}.ts`))).toBe(true);
    expect(
      inputs.filter(path =>
        /src\/(reader|writer|objects|html)\/|core\/(xml-templates|style-manager|zip-manager)/.test(
          path
        )
      )
    ).toEqual([]);
    expect(inputs.filter(path => /src\/grid\/(tanstack|ag-grid|mui)\.ts$/.test(path)).length).toBe(
      1
    );
  });

  it.each(['ExcelWriter', 'ExcelReader', 'Workbook', 'objectsToSheet', 'tableToSheet'])(
    '%s leaves the grid adapters out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.filter(path => path.includes('src/grid/'))).toEqual([]);
    }
  );

  it.each(['downloadXlsx', 'xlsxResponse', 'toReadableStream'])(
    '%s leaves the writer out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(
        inputs.filter(path =>
          /src\/(writer\/|core\/(xml-templates|style-manager|zip-manager))/.test(path)
        )
      ).toEqual([]);
    }
  );

  it.each(['ExcelWriter', 'ExcelReader', 'Workbook', 'createExcelWorkbookStream', 'csvToRows'])(
    '%s leaves the .xls reader and writer out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.filter(path => path.includes('src/xls/'))).toEqual([]);
    }
  );

  it('parseXls leaves the .xls writer and the .xlsx writer out of the bundle', async () => {
    const inputs = await bundledInputs('parseXls');

    expect(
      inputs.filter(path =>
        /src\/(writer\/|xls\/(write|formula-encode|function-signatures|styles-write|cfb-write|biff-writer))/.test(
          path
        )
      )
    ).toEqual([]);
  });

  it('createXlsBuffer leaves the .xls reader and the .xlsx writer out of the bundle', async () => {
    const inputs = await bundledInputs('createXlsBuffer');

    expect(
      inputs.filter(path =>
        /src\/(writer\/|reader\/(index|xml|cells)|xls\/(index|formula|cfb|strings)\.ts|core\/(xml-templates|zip-manager))/.test(
          path
        )
      )
    ).toEqual([]);
  });
});

const COMPRESSOR = ['crc32', 'deflate', 'format', 'huffman', 'records', 'zip'];
const DECOMPRESSOR = ['directory', 'format', 'huffman', 'inflate', 'unzip'];

describe('ZIP code in the bundle', () => {
  it.each([
    ['ExcelWriter', COMPRESSOR],
    ['createOdsBuffer', COMPRESSOR],
    ['createXlsbBuffer', COMPRESSOR],
    ['createExcelWorkbookStream', ['crc32', 'format', 'records']],
    ['ExcelReader', DECOMPRESSOR],
    ['parseOds', DECOMPRESSOR],
    ['parseXlsb', DECOMPRESSOR],
    ['detectSpreadsheetFormat', DECOMPRESSOR],
    ['streamSheetRows', ['directory', 'format', 'huffman', 'inflate']],
    ['createXlsBuffer', []],
    ['csvToRows', []],
    ['hyperlink', []],
  ])('%s carries only the ZIP modules it runs', async (name, expected) => {
    const inputs = await bundledInputs(name);
    const modules = inputs.flatMap(path => /src\/zip\/(.+)\.ts$/.exec(path)?.[1] ?? []);

    expect(modules.toSorted()).toEqual(expected);
  });
});

describe('Runtime dependencies', () => {
  const root = fileURLToPath(new URL('..', import.meta.url));

  it('package.json declares none', () => {
    const manifest = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'));

    expect(manifest.dependencies).toBeUndefined();
    expect(manifest.peerDependencies).toBeUndefined();
    expect(manifest.optionalDependencies).toBeUndefined();
  });

  it('src imports only its own files, Node modules and the package itself', async () => {
    const result = await build({
      entryPoints: [
        'index.ts',
        'sheetjs/index.ts',
        'worker/index.ts',
        'worker/script.mts',
        'cli/index.ts',
      ].map(path => join(root, 'src', path)),
      bundle: true,
      packages: 'external',
      external: ['virtual:*'],
      platform: 'node',
      format: 'esm',
      outdir: 'unwritten',
      write: false,
      metafile: true,
      logLevel: 'silent',
    });
    const packages = Object.values(result.metafile.inputs)
      .flatMap(input => input.imports)
      .filter(({ external }) => external)
      .map(({ path }) => path)
      .filter(path => !/^(\.|node:|virtual:excel-bridge-|excel-bridge$)/.test(path));

    expect(packages).toEqual([]);
  });
});
