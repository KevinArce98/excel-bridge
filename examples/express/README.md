# Express

An Express server with two downloads: a small styled file built in memory, and a 100,000-row file streamed as it is written.

[Open in StackBlitz](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/express)

## Run it

Node.js 20.19, 22.13 or 24 and later.

```bash
npm install
npm start
```

Open `http://localhost:3000` and click a link. Set `PORT` to use another port.

## Two things to know

- The writers return a plain `Uint8Array`, not a `Buffer`. Express 4 sends a `Uint8Array` as JSON, so `server.mjs` wraps it with `Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)` before `res.send`.
- `createExcelWorkbookStream` yields `Uint8Array` chunks, which `Readable.from` turns into a stream you can `pipe` to the response.

See [Stream big exports](https://kevinarce98.github.io/excel-bridge/guide/streaming/) and [Framework recipes](https://kevinarce98.github.io/excel-bridge/guide/recipes/).
