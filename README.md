<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/banner-dark.png" />
  <img src="assets/banner-light.png" alt="excel-bridge: read and write styled .xlsx in the browser and Node. The ExcelWriter import weighs 16.7 KB min+gzip." width="100%" />
</picture>

<br />

**Read and write styled `.xlsx` files in the browser and Node.js, without shipping ExcelJS or SheetJS.**

Import a class and your bundler ships only that part: the writer adds 15.2 KB min+gzip.

<br />

[![Live demo](https://img.shields.io/badge/demo-live-22c55e?labelColor=16191c)](https://excel-bridge.kevinarias.dev/)
[![npm version](https://img.shields.io/npm/v/excel-bridge?logo=npm&label=npm&color=22c55e)](https://www.npmjs.com/package/excel-bridge)
[![npm downloads](https://img.shields.io/npm/dm/excel-bridge?label=downloads&color=22c55e)](https://www.npmjs.com/package/excel-bridge)
[![ExcelWriter size](https://img.shields.io/badge/ExcelWriter-15.2%20KB%20min%2Bgzip-22c55e?labelColor=16191c)](https://excel-bridge.kevinarias.dev/performance/)
[![CI](https://img.shields.io/github/actions/workflow/status/KevinArce98/excel-bridge/ci.yml?branch=main&label=CI&logo=github)](https://github.com/KevinArce98/excel-bridge/actions)
[![types](https://img.shields.io/npm/types/excel-bridge?color=22c55e)](https://www.npmjs.com/package/excel-bridge)
[![license](https://img.shields.io/npm/l/excel-bridge?color=22c55e)](./LICENSE)

<sub>[Documentation](https://excel-bridge.kevinarias.dev/getting-started/) · [Documentación en español](https://excel-bridge.kevinarias.dev/es/getting-started/) · [Live demo](https://excel-bridge.kevinarias.dev/) · [API reference](https://excel-bridge.kevinarias.dev/api/) · [Upgrading](./UPGRADING.md)</sub>

</div>

<!-- channel:prerelease -->
> **This is the 3.1 release candidate.** Install it with `npm install excel-bridge@next`. A plain `npm install excel-bridge` still installs the stable 3.0.
>
> 3.1 has no runtime dependencies: its own ZIP and DEFLATE code replaces `fflate`. If your code imports `fflate` without declaring it, see [Upgrading](./UPGRADING.md#from-30-to-31). What is new: [CHANGELOG](https://github.com/KevinArce98/excel-bridge/blob/next/CHANGELOG.md). The documentation website moves to 3.1 when 3.1.0 is released. Until then, read the pages in [site/content](https://github.com/KevinArce98/excel-bridge/tree/next/site/content/en).
>
> Found a problem? [Open an issue](https://github.com/KevinArce98/excel-bridge/issues/new).
<!-- /channel:prerelease -->

---

> **Coming from SheetJS?** If `npm audit` flags `xlsx@0.18.5`, see [your options and a call-by-call migration](https://excel-bridge.kevinarias.dev/migrate/sheetjs/#if-npm-audit-flags-xlsx).

## Why excel-bridge

- **Small and tree-shakeable.** `ExcelWriter` adds 15.2 KB and `ExcelReader` 14.4 KB min+gzip. Import only the class you need. ESM and CJS builds.
- **Read and write.** Cell styles with per-side and diagonal borders, rich text, formulas with stored results, dates, merged cells, freeze panes, row heights, conditional formatting with data bars and icon sets, data validation, autofilters, hyperlinks, images, charts, pivot tables, notes and threaded comments, Excel tables, sheet protection, hidden sheets and multi-sheet workbooks.
- **Edit and fill templates.** Insert, delete and duplicate rows and columns with formulas, merges and ranges following along, and fill a styled template row once per item while the template keeps its charts, images and pivot tables.
- **Other formats.** Read and write Excel 97-2003 `.xls`, `.xlsb` and OpenDocument `.ods` with separate functions that use the same typed workbook as `.xlsx`.
- **One API for the browser and Node.js.** `Blob` and `File` in the browser, `Uint8Array` in Node.js.
- **TypeScript-first.** Typed cells, typed styles and typed errors.
- **Built for large files.** A streaming writer for million-row exports, a row-by-row reader that also takes a one-way stream such as `fetch().body` or `fs.createReadStream`, and reader limits for files you did not make.
- **Export a data grid in one call.** Adapters for TanStack Table, AG Grid and MUI X Data Grid turn what the grid shows into a sheet.
- **No runtime dependencies.** The ZIP, DEFLATE and XML code is part of the library, so `npm install` adds one package.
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

The full documentation, in English and Spanish, is at **[excel-bridge.kevinarias.dev](https://excel-bridge.kevinarias.dev/getting-started/)**:

- [Getting started](https://excel-bridge.kevinarias.dev/getting-started/) · [Write values and formulas](https://excel-bridge.kevinarias.dev/guide/values/) · [Style cells](https://excel-bridge.kevinarias.dev/guide/styling/) · [Lay out sheets](https://excel-bridge.kevinarias.dev/guide/layout/) · [Add rules](https://excel-bridge.kevinarias.dev/guide/rules/)
- [Notes, tables and protection](https://excel-bridge.kevinarias.dev/guide/notes-tables/) · [Read a workbook](https://excel-bridge.kevinarias.dev/guide/reading/) · [Rows as objects](https://excel-bridge.kevinarias.dev/guide/objects/) · [Edit a workbook](https://excel-bridge.kevinarias.dev/guide/workbook/) · [Fill a template](https://excel-bridge.kevinarias.dev/guide/templates/) · [Export a data grid](https://excel-bridge.kevinarias.dev/guide/data-grids/) · [Stream big exports](https://excel-bridge.kevinarias.dev/guide/streaming/) · [Handle errors and limits](https://excel-bridge.kevinarias.dev/guide/errors/)
- [API reference](https://excel-bridge.kevinarias.dev/api/) · [Performance and size](https://excel-bridge.kevinarias.dev/performance/) · [Limits and alternatives](https://excel-bridge.kevinarias.dev/limitations/) · [Upgrading](./UPGRADING.md)
- For AI assistants: [llms.txt](https://excel-bridge.kevinarias.dev/llms.txt) and [llms-full.txt](https://excel-bridge.kevinarias.dev/llms-full.txt), also [in Spanish](https://excel-bridge.kevinarias.dev/es/llms.txt).

## Guides

- **Migrate:** [from ExcelJS](https://excel-bridge.kevinarias.dev/migrate/exceljs/) · [from SheetJS](https://excel-bridge.kevinarias.dev/migrate/sheetjs/) · [from write-excel-file](https://excel-bridge.kevinarias.dev/migrate/write-excel-file/)
- **[Framework recipes](https://excel-bridge.kevinarias.dev/guide/recipes/):** Next.js, Express, Hono on Cloudflare Workers, React, Vue, a Web Worker for untrusted uploads and a Node.js streaming export.
- **[FAQ](https://excel-bridge.kevinarias.dev/faq/):** dates, `res.send`, charts, size, runtimes, untrusted files and CSV.

## When another library fits better

excel-bridge writes reports and reads them back. It is not the right tool for:

- **Charts beyond the common types, or editing a file while keeping every byte you did not touch.** `chart()` writes column, bar, line, area, pie, doughnut and scatter charts, and `Workbook` keeps charts, pivot tables, macros and other parts only when you pass its [optional parts](https://excel-bridge.kevinarias.dev/guide/workbook/#optional-parts).
- **Very large files you must read with their styles.** [`streamSheetRows`](https://excel-bridge.kevinarias.dev/guide/reading/#read-a-large-file-row-by-row) reads values row by row, and cell styles when you ask, but not merges, rules or images.
- **Every detail of `.xls`, `.xlsb` or ODS.** excel-bridge covers values and layout, and styles and formulas in part: see the limits page. SheetJS and hucre cover more. CSV is covered by `sheetToCsv` and `csvToRows`.

It is not the smallest on every row of the [size comparison](https://excel-bridge.kevinarias.dev/performance/), and CI opens its output in LibreOffice but not in Excel or Google Sheets. [Limits and alternatives](https://excel-bridge.kevinarias.dev/limitations/) has the full list.

## Security

Report vulnerabilities privately through [GitHub security advisories](https://github.com/KevinArce98/excel-bridge/security/advisories/new) (see [SECURITY.md](./SECURITY.md)). Strings are always written as text, so user data cannot become a formula. The reader has [limits](https://excel-bridge.kevinarias.dev/guide/errors/) but is not hardened for untrusted files beyond them.

## Contributing

Issues and pull requests are welcome. [CONTRIBUTING.md](./CONTRIBUTING.md) explains how to set up the project, which checks to run and how commits are written. Everyone taking part follows the [Code of Conduct](./CODE_OF_CONDUCT.md).

## License

[MIT](./LICENSE) © [Kevin Arias](https://github.com/KevinArce98)

Microsoft Excel is a trademark of Microsoft. This project is not affiliated with Microsoft.
