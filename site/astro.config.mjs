import { defineConfig } from 'astro/config';
import { existsSync, renameSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { SITE } from './src/lib/site.mjs';

const nestedNotFoundPages = {
  name: 'nested-not-found-pages',
  hooks: {
    'astro:build:done': ({ dir }) => {
      const output = fileURLToPath(dir);
      const nested = `${output}es/404/index.html`;
      if (!existsSync(nested)) return;
      renameSync(nested, `${output}es/404.html`);
      rmSync(`${output}es/404`, { recursive: true, force: true });
    },
  },
};

export default defineConfig({
  site: SITE,
  trailingSlash: 'always',
  build: { format: 'directory' },
  devToolbar: { enabled: false },
  integrations: [nestedNotFoundPages],
});
