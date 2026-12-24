import { fileURLToPath } from 'node:url';
import { configDefaults, defineConfig } from 'vitest/config';
import { workerSourcesVitePlugin } from './scripts/worker-sources.mjs';

export default defineConfig({
  plugins: [workerSourcesVitePlugin()],
  resolve: {
    alias: [
      {
        find: /^excel-bridge$/,
        replacement: fileURLToPath(new URL('./src/index.ts', import.meta.url)),
      },
    ],
  },
  test: {
    include: ['tests/**/*.test.ts'],
    exclude: [...configDefaults.exclude, 'tests/browser/**'],
    testTimeout: 30_000,
    typecheck: {
      enabled: true,
      include: ['tests/types/**/*.test-d.ts'],
      tsconfig: 'tests/types/tsconfig.json',
    },
    coverage: {
      provider: 'v8',
      include: ['src/**'],
      reporter: ['text-summary', 'lcov'],
      thresholds: {
        statements: 95,
        branches: 92,
        functions: 94,
        lines: 96,
      },
    },
  },
});
