import { defineConfig } from 'tsup';
import type { Options } from 'tsup';
import { workerOptions, workerSourcesEsbuildPlugin } from './scripts/worker-sources.mjs';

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

const workerScript = workerOptions('src/worker/script.mts');

export default defineConfig([
  {
    ...library,
    entry: { index: 'src/index.ts' },
    clean: ['!cli.js', '!sheetjs/**', '!worker/**'],
  },
  { ...library, entry: { 'sheetjs/index': 'src/sheetjs/index.ts' }, clean: false },
  {
    ...library,
    entry: { 'worker/index': 'src/worker/index.ts' },
    clean: false,
    external: ['excel-bridge'],
    esbuildPlugins: [workerSourcesEsbuildPlugin],
  },
  {
    entry: { 'worker/excel-bridge.worker': 'src/worker/script.mts' },
    format: ['iife'],
    platform: 'browser',
    target: workerScript.target,
    minify: true,
    dts: true,
    clean: false,
    sourcemap: false,
    splitting: false,
    outExtension: () => ({ js: '.js', dts: '.d.ts' }),
  },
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
