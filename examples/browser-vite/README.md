# Browser with Vite

A Vite page that writes a styled file and downloads it with `downloadXlsx`, and reads a picked `.xlsx` with `ExcelReader.parseFromFile` into a table. Everything runs in the browser.

[Open in StackBlitz](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/browser-vite)

## Run it

Node.js 20.19, 22.13 or 24 and later.

```bash
npm install
npm run dev
```

Open the URL Vite prints. Click **Download sales.xlsx**, then pick that file, or any other `.xlsx`, under **Read**.

## What it shows

- `new ExcelWriter().createWorkbook(sheets)` returns a `Blob`, and `downloadXlsx(blob, 'sales')` starts the download.
- `await reader.parseFromFile(file)` reads the `File` from the input. The reader has limits set, and the page refuses files over 10 MB before parsing. For public uploads, parse in a Web Worker as shown in [Framework recipes](https://kevinarce98.github.io/excel-bridge/guide/recipes/#a-web-worker-for-untrusted-uploads).
- Each read cell has a `type`, so `formatCell` can format dates differently from other values.

Run `npm run build` to see the size of the bundle Vite produces.
