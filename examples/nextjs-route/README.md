# Next.js route handler

A Next.js App Router route handler that streams a 1,000-row orders file as a download. The only source file is [`app/api/report/route.ts`](./app/api/report/route.ts).

[Open in StackBlitz](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/nextjs-route)

## Run it

Node.js 20.19, 22.13 or 24 and later.

```bash
npm install
npm run dev
```

Open `http://localhost:3000/api/report` and the browser downloads `orders.xlsx`. On the first run Next.js writes a `tsconfig.json` and a `next-env.d.ts` next to `package.json`.

## How it works

- `objectsToStreamingSheet` turns an async iterable of objects into a streaming sheet with a header row.
- `createExcelWorkbookStream` yields the file as `Uint8Array` chunks while the rows are read.
- `xlsxResponse` wraps the chunks in a `Response` with the `.xlsx` content type and a `Content-Disposition` header. It waits for the first chunk, so an invalid sheet name or style rejects before the response starts.

To add the route to your own app, copy `route.ts` into any folder under `app/` and replace `loadOrders` with your data source. See [Stream big exports](https://kevinarce98.github.io/excel-bridge/guide/streaming/) and [Framework recipes](https://kevinarce98.github.io/excel-bridge/guide/recipes/).
