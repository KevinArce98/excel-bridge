# Examples

Small runnable projects that install the published `excel-bridge` package from npm. Each folder has its own `package.json` and README, and opens in StackBlitz without a local install.

| Example | What it shows | StackBlitz |
| --- | --- | --- |
| [`node-export`](./node-export/) | A plain Node.js ESM script that writes a styled report to disk | [Open](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/node-export) |
| [`express`](./express/) | An Express server that sends a file from memory and streams a large one | [Open](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/express) |
| [`nextjs-route`](./nextjs-route/) | A Next.js App Router route handler that streams a download with `xlsxResponse` | [Open](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/nextjs-route) |
| [`browser-vite`](./browser-vite/) | A Vite page that downloads a file with `downloadXlsx` and reads an upload | [Open](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/browser-vite) |

## Run one locally

```bash
cd examples/node-export
npm install
npm start
```

Each README lists its own commands. The examples are not part of the library build, its tests or its lint and format checks.

More snippets for Next.js, Express, Hono, React, Vue and Web Workers are in [Framework recipes](https://kevinarce98.github.io/excel-bridge/guide/recipes/).
