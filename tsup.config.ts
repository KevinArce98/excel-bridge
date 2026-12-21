import { defineConfig } from 'tsup';
import type { Options } from 'tsup';

const library: Options = {
  format: ['cjs', 'esm'],
  dts: true,
  sourcemap: true,
  splitting: false,
  minify: false,
  esbuildOptions(options) {
    options.sourcesContent = false;
  },
};

export default defineConfig([
  { ...library, entry: { index: 'src/index.ts' }, clean: ['!cli.js', '!sheetjs/**'] },
  { ...library, entry: { 'sheetjs/index': 'src/sheetjs/index.ts' }, clean: false },
  {
    entry: { cli: 'src/cli/index.ts' },
    format: ['cjs'],
    platform: 'node',
    target: 'node20',
    dts: false,
    clean: false,
    sourcemap: false,
    splitting: false,
    banner: { js: '#!/usr/bin/env node' },
  },
]);
