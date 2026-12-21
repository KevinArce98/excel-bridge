import { describe, it, expect } from 'vitest';
import { fileURLToPath } from 'node:url';
import { dirname } from 'node:path';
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
    '%s leaves sheetView, pageSetup, definedNames, image, note, table and protection out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(
        inputs.filter(path => /src\/(setup|images|notes|tables|protection)\//.test(path))
      ).toEqual([]);
    }
  );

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
    '%s needs neither the .xlsx reader, the writer nor fflate',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.some(path => path.includes('src/xls/'))).toBe(true);
      expect(
        inputs.filter(path =>
          /src\/(reader|writer|workbook)\/|core\/(zip-manager|xml-templates|style-manager)|fflate/.test(
            path
          )
        )
      ).toEqual([]);
    }
  );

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
});
