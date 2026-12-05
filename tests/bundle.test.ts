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
    '%s leaves sheetView, pageSetup, definedNames and image out of the bundle',
    async name => {
      const inputs = await bundledInputs(name);

      expect(inputs.filter(path => /src\/(setup|images)\//.test(path))).toEqual([]);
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
