<div align="center">

<img src="https://raw.githubusercontent.com/KevinArce98/excel-bridge/main/assets/banner.svg" alt="excel-bridge — the lightweight Excel toolkit for TypeScript" width="100%" />

<br />

**Read and write styled `.xlsx` files in the browser and Node.js, without shipping ExcelJS or SheetJS.**

Import a class and your bundler ships only that part: the writer adds 14.6 KB min+gzip.

<br />

[![Live demo](https://img.shields.io/badge/demo-live-22c55e?labelColor=1e293b)](https://kevinarce98.github.io/excel-bridge/)
[![npm version](https://img.shields.io/npm/v/excel-bridge?logo=npm&label=npm&color=22c55e)](https://www.npmjs.com/package/excel-bridge)
[![npm downloads](https://img.shields.io/npm/dm/excel-bridge?label=downloads&color=22c55e)](https://www.npmjs.com/package/excel-bridge)
[![ExcelWriter size](https://img.shields.io/badge/ExcelWriter-14.6%20KB%20min%2Bgzip-22c55e?labelColor=1e293b)](https://kevinarce98.github.io/excel-bridge/performance/)
[![CI](https://img.shields.io/github/actions/workflow/status/KevinArce98/excel-bridge/ci.yml?branch=main&label=CI&logo=github)](https://github.com/KevinArce98/excel-bridge/actions)
[![types](https://img.shields.io/npm/types/excel-bridge?color=22c55e)](https://www.npmjs.com/package/excel-bridge)
[![license](https://img.shields.io/npm/l/excel-bridge?color=22c55e)](./LICENSE)

<sub>[Documentation](https://kevinarce98.github.io/excel-bridge/getting-started/) · [Documentación en español](https://kevinarce98.github.io/excel-bridge/es/getting-started/) · [Live demo](https://kevinarce98.github.io/excel-bridge/) · [API reference](https://kevinarce98.github.io/excel-bridge/api/) · [Upgrading](./UPGRADING.md)</sub>

</div>

<!-- channel:prerelease -->
> **This is the 2.2 release candidate.** Install it with `npm install excel-bridge@next`. A plain `npm install excel-bridge` still installs the stable 2.1.
>
> 2.2 has no breaking changes. What is new: [CHANGELOG](https://github.com/KevinArce98/excel-bridge/blob/next/CHANGELOG.md). The documentation website moves to 2.2 when 2.2.0 is released. Until then, read the pages in [docs-src](https://github.com/KevinArce98/excel-bridge/tree/next/docs-src/en).
>
> Found a problem? [Open an issue](https://github.com/KevinArce98/excel-bridge/issues/new).
<!-- /channel:prerelease -->

---

> **Coming from SheetJS?** If `npm audit` flags `xlsx@0.18.5`, see [your options and a call-by-call migration](https://kevinarce98.github.io/excel-bridge/migrate/sheetjs/#if-npm-audit-flags-xlsx).

## Why excel-bridge

- **Small and tree-shakeable.** `ExcelWriter` adds 14.6 KB and `ExcelReader` 11.9 KB min+gzip. Import only the class you need. ESM and CJS builds.
- **Read and write.** Cell styles with per-side borders, formulas with stored results, dates, merged cells, freeze panes, row heights, conditional formatting, data validation, autofilters, hyperlinks, hidden sheets and multi-sheet workbooks.
- **One API for the browser and Node.js.** `Blob` and `File` in the browser, `Uint8Array` in Node.js.
- **TypeScript-first.** Typed cells, typed styles and typed errors.
- **Built for large files.** A streaming writer for million-row exports, a row-by-row reader for large uploads, and reader limits for files you did not make.
- **One dependency.** `fflate`. The reader has its own small XML tokenizer.
- **Signed releases.** Releases from 1.2.0 on are published to npm with [provenance](https://docs.npmjs.com/generating-provenance-statements).

## Install

```bash
npm install excel-bridge
```

`pnpm add excel-bridge`, `yarn add excel-bridge` and `bun add excel-bridge` work the same way.

## Write and read

```typescript
import fs from 'node:fs';
import { ExcelReader, ExcelWriter } from 'excel-bridge';

const header = { bold: true, background: '#4472C4', color: '#FFFFFF' };

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Product', 'Price', 'Qty', 'Total'],
      ['Laptop', 999.99, 5, { formula: 'B2*C2' }],
      ['Mouse', 29.99, 20, { formula: 'B3*C3' }],
    ],
    styles: { '0-0': header, '0-1': header, '0-2': header, '0-3': header },
    options: { name: 'Sales', freezePane: { row: 1 }, autoWidth: true },
  },
]);

fs.writeFileSync('sales.xlsx', bytes);

const workbook = new ExcelReader().parseFromBuffer(fs.readFileSync('sales.xlsx'));
workbook.sheets[0].data.forEach(row => row.forEach(cell => console.log(cell.coordinate, cell.type, cell.value)));
```

In the browser, `createWorkbook` returns a `Blob` and `parseFromFile` reads a `File`. The writers return a plain `Uint8Array`, not a `Buffer`.

## Documentation

The full documentation, in English and Spanish, is at **[kevinarce98.github.io/excel-bridge](https://kevinarce98.github.io/excel-bridge/getting-started/)**:

- [Getting started](https://kevinarce98.github.io/excel-bridge/getting-started/) · [Write values and formulas](https://kevinarce98.github.io/excel-bridge/guide/values/) · [Style cells](https://kevinarce98.github.io/excel-bridge/guide/styling/) · [Lay out sheets](https://kevinarce98.github.io/excel-bridge/guide/layout/) · [Add rules](https://kevinarce98.github.io/excel-bridge/guide/rules/)
- [Read a workbook](https://kevinarce98.github.io/excel-bridge/guide/reading/) · [Rows as objects](https://kevinarce98.github.io/excel-bridge/guide/objects/) · [Edit a workbook](https://kevinarce98.github.io/excel-bridge/guide/workbook/) · [Stream big exports](https://kevinarce98.github.io/excel-bridge/guide/streaming/) · [Handle errors and limits](https://kevinarce98.github.io/excel-bridge/guide/errors/)
- [API reference](https://kevinarce98.github.io/excel-bridge/api/) · [Performance and size](https://kevinarce98.github.io/excel-bridge/performance/) · [Limits and alternatives](https://kevinarce98.github.io/excel-bridge/limitations/) · [Upgrading](./UPGRADING.md)

## Guides

- **Migrate:** [from ExcelJS](https://kevinarce98.github.io/excel-bridge/migrate/exceljs/) · [from SheetJS](https://kevinarce98.github.io/excel-bridge/migrate/sheetjs/) · [from write-excel-file](https://kevinarce98.github.io/excel-bridge/migrate/write-excel-file/)
- **[Framework recipes](https://kevinarce98.github.io/excel-bridge/guide/recipes/):** Next.js, Express, Hono on Cloudflare Workers, React, Vue, a Web Worker for untrusted uploads and a Node.js streaming export.
- **[FAQ](https://kevinarce98.github.io/excel-bridge/faq/):** dates, `res.send`, charts, size, runtimes, untrusted files and CSV.
- **[Examples](./examples/):** runnable Node.js, Express, Next.js and Vite projects, each with a StackBlitz link.

## When another library fits better

excel-bridge writes reports and reads them back. It is not the right tool for:

- **Images, charts, comments, pivot tables or editing a file while keeping everything you did not touch.** ExcelJS and hucre cover many of these.
- **Very large files you must read from a one-way stream, or with their styles.** [`streamSheetRows`](https://kevinarce98.github.io/excel-bridge/guide/reading/#read-a-large-file-row-by-row) reads values row by row from bytes or a `Blob`, not from a one-way `ReadableStream`.
- **CSV, ODS or legacy `.xls`.** Use hucre or SheetJS.

It is not the smallest on every row of the [size comparison](https://kevinarce98.github.io/excel-bridge/performance/), and CI opens its output in LibreOffice but not in Excel or Google Sheets. [Limits and alternatives](https://kevinarce98.github.io/excel-bridge/limitations/) has the full list.

## Security

Report vulnerabilities privately through [GitHub security advisories](https://github.com/KevinArce98/excel-bridge/security/advisories/new) (see [SECURITY.md](./SECURITY.md)). Strings are always written as text, so user data cannot become a formula. The reader has [limits](https://kevinarce98.github.io/excel-bridge/guide/errors/) but is not hardened for untrusted files beyond them.

## Contributing

Issues and pull requests are welcome. [CONTRIBUTING.md](./CONTRIBUTING.md) explains how to set up the project, which checks to run and how commits are written. Everyone taking part follows the [Code of Conduct](./CODE_OF_CONDUCT.md).

## License

[MIT](./LICENSE) © [Kevin Arias](https://github.com/KevinArce98)

Microsoft Excel is a trademark of Microsoft. This project is not affiliated with Microsoft.
