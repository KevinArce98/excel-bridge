import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');

export const WORKER_SCRIPTS = {
  'virtual:excel-bridge-reader-worker': 'src/worker/reader-script.mts',
  'virtual:excel-bridge-writer-worker': 'src/worker/writer-script.mts',
};

const NAMESPACE = 'excel-bridge-worker';
const VITE_PREFIX = '\0';

export const workerOptions = entry => ({
  entryPoints: [join(root, entry)],
  bundle: true,
  minify: true,
  format: 'iife',
  platform: 'browser',
  target: 'es2022',
  legalComments: 'none',
  logLevel: 'silent',
});

export const buildWorkerSource = async entry => {
  const result = await build({ ...workerOptions(entry), write: false });
  return result.outputFiles[0].text;
};

const sourceModule = async id =>
  `export default ${JSON.stringify(await buildWorkerSource(WORKER_SCRIPTS[id]))};`;

export const workerSourcesEsbuildPlugin = {
  name: 'excel-bridge-worker-sources',
  setup(pluginBuild) {
    pluginBuild.onResolve({ filter: /^virtual:excel-bridge-(reader|writer)-worker$/ }, args => ({
      path: args.path,
      namespace: NAMESPACE,
    }));
    pluginBuild.onLoad({ filter: /.*/, namespace: NAMESPACE }, async args => ({
      contents: await sourceModule(args.path),
      loader: 'js',
    }));
  },
};

export const workerSourcesVitePlugin = () => ({
  name: 'excel-bridge-worker-sources',
  enforce: 'pre',
  resolveId: id => (id in WORKER_SCRIPTS ? VITE_PREFIX + id : undefined),
  load: id =>
    id.startsWith(VITE_PREFIX) && id.slice(1) in WORKER_SCRIPTS
      ? sourceModule(id.slice(1))
      : undefined,
});
