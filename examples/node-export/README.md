# Node.js export

A plain Node.js ESM script that writes a styled orders report to `orders-report.xlsx`: a styled header, dates, number formats, formulas with a sum row, a status dropdown, a conditional format, a filter and a second sheet.

[Open in StackBlitz](https://stackblitz.com/github/KevinArce98/excel-bridge/tree/main/examples/node-export)

## Run it

Node.js 20.19, 22.13 or 24 and later.

```bash
npm install
npm start
```

The script prints the path and size of the file it wrote. Open `orders-report.xlsx` in a spreadsheet app.

## What to read next

- [Style cells](https://kevinarce98.github.io/excel-bridge/guide/styling/)
- [Add rules](https://kevinarce98.github.io/excel-bridge/guide/rules/)
- [Stream big exports](https://kevinarce98.github.io/excel-bridge/guide/streaming/) for files too large to hold in memory
