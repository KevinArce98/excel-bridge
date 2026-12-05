# Product

<!-- impeccable:product-schema 1 -->

## Platform

web

## Stack

Two static surfaces, both served by GitHub Pages from the `docs/` folder on `main`, with no framework. The demo/landing page is a single self-contained `docs/index.html` (HTML + CSS + a single ES module) that loads the library at runtime as browser ESM from jsDelivr (`https://cdn.jsdelivr.net/npm/excel-bridge@<version>/+esm`), so it runs the actual published npm package. The documentation, in English and Spanish, is written in Markdown in `docs-src/` and turned into `docs/**/index.html` by `scripts/build-docs.mjs` (CSS and JS in `docs/assets/`); the generated HTML is committed and CI fails when it is out of date (`pnpm run docs:check`), and every example in it is type-checked and run (`pnpm run docs:examples`). A framework was rejected for both: it would add dependencies and fight the design system for no benefit.

## Users

Developers choosing an `.xlsx` read/write library for TypeScript/JavaScript that runs in both the browser (`File`/`Blob`) and Node.js (`Uint8Array`). Typically evaluating against ExcelJS or SheetJS and looking for something lighter and tree-shakeable to drop into a front-end bundle. They arrive from npm, GitHub, or a search, and decide quickly based on size, capability, and proof.

## Product Purpose

`excel-bridge` reads and writes `.xlsx` spreadsheets in the browser and Node.js without pulling in ExcelJS or SheetJS. The demo/landing page exists to let a developer understand what the library is and try it for real in under a minute, then install it. Success = the visitor generates or reads a real `.xlsx` in the browser and leaves with the install command. The documentation exists to let a developer who has chosen the library do each task from a page they can read in a few minutes, with examples that run, and to say plainly what the library does not do. The README is only the entry: what it is, how to install it, one example, and where the documentation is.

## Positioning

One tree-shakeable package: import a class and a bundler ships only that part. One runtime dependency (`fflate` for zip; the reader has its own small XML tokenizer), ESM **and** CJS, TypeScript-first, synchronous. One API spans browser and Node; reading and writing buffers is synchronous, while reading a `File` and streaming are async. Read **and** write — cell styles, formulas, dates, merged cells, freeze panes, conditional formatting, data validation, autofilters, hyperlinks, hidden sheets, multi-sheet — plus a streaming writer for very large exports and a `Workbook` load/edit/save API for files the library can model. The defensible claim is the combination, stated with its limits: SheetJS gates styling/conditional-formatting/streaming behind its Pro edition; ExcelJS carries a large CJS-first runtime; newer libraries such as hucre cover more features at 3x the writer size. It is not the smallest on every row and does not do images, charts, comments, tables, diagonal borders or file-preserving edits.

## Operating Context

Evaluation happens at a desk, in a browser, alongside npm, GitHub, and Bundlephobia tabs. Developers compare install size, skim a README, and want to try before adopting (the demo and the documentation answer that). The demo therefore runs the real published package client-side: build a styled workbook and download it (open in Excel to verify), or drop in an existing `.xlsx` and see it parsed. The page is the trial.

## Capabilities and Constraints

Confirmed capabilities (published 2.0.0):

- `ExcelBridge.read` / `readFromFile` / `write` / `writeBuffer` entry points.
- Classes: `Workbook` (load/edit/save), `ExcelReader`, `ExcelWriter`.
- Cell styling: background, bold, italic, underline, color, fontSize, fontName, align, verticalAlign, wrapText, numberFormat, and borders (all four sides, a line style, or per side; 13 line styles, RGB colours). `Date` cells take their style too.
- Formulas (`{ formula, result? }` with an optional cached result; a plain string is always text, and `{ text }` means the same), error values (`{ error }`), `Date` → Excel serial conversion, merged cells, freeze panes, column widths / autoWidth, row heights, hidden rows and hidden columns (writers, reader and `Workbook`).
- Conditional formatting: `cellValue`, `expression`, `colorScale` — written and read back, and kept by a `Workbook` round trip.
- Data validation builders: `list`, `wholeNumber`, `decimal`, `textLength`, `dateBetween`; the types `time` and `custom` are written from plain objects. Rules are read back in full and kept by a `Workbook` round trip.
- AutoFilter (`options.autoFilter`) and hyperlinks (`hyperlinks` array, `hyperlink.url` / `email` / `internal` builders; `http`, `https`, `mailto` and in-workbook locations) — written by both writers, read back, and kept by a `Workbook` round trip.
- Streaming writer: `createExcelWorkbookStream` / `streamToBuffer` for million-row exports from sync/async iterables.
- Shared strings opt-in (ExcelWriter only); coordinate + date helper utilities; hidden and very hidden sheets (`state`).
- Input checks that throw: sheet names (Excel's rules), hex colours, border line styles, finite numbers, valid dates, error values, `{ formula: '' }`, row heights (above 0, at most 409.5) and row and column indexes.

Constraints:

- Inline strings by default (enable `sharedStrings: true` for smaller files with repeated text).
- `{ formula }` without `result` is written without a cached value; the workbook asks Excel to recalculate on open (`fullCalcOnLoad`). Pass `result` to store one.
- Node engines `^20.19.0 || ^22.13.0 || >=24`; browsers need ES2022 + `File`/`Blob`; full Excel compatibility targets Excel 2016+.
- The streaming writer does not support `autoWidth`, `validations`, `conditionalFormats`, `sharedStrings` or sheet `state`.
- Strings are always text, so user data cannot become a formula; no diagonal borders, no sheet defaults (default row height and column width, outline levels); theme and indexed border colours read as black.
- `Workbook` rebuilds the file from its model: images, charts, comments, tables, defined names, print setup, themes and macros of a loaded file are dropped.
- The reader holds the whole file in memory, rejects out-of-grid references, and refuses files over configurable limits (`maxCells` 5,000,000, `maxPartBytes` 256 MiB, `maxTotalBytes` 512 MiB, `maxSheets` 1,000 by default); it is not hardened for untrusted files beyond that. 1904 dates, ISO date cells, `_x000D_` escapes and split panes are read. Known read gap: a shared-formula follower reads as its cached value without a formula.

## Brand Commitments

- Name `excel-bridge`, always lowercase, hyphenated. Wordmark treatment: `excel` near-white, `-` slate, `bridge` green.
- Existing brand asset: [assets/banner.svg](assets/banner.svg).
- Palette in use across the banner and npm badges: ground navy `#0F172A → #1E293B`, surface `#1B2336`, hairline `#334155`, accent green `#22C55E` with `#34D399` highlight; slate text scale `#F8FAFC / #CBD5E1 / #94A3B8 / #64748B`.
- Type: JetBrains Mono for the wordmark and code; Inter for prose.
- License MIT © Kevin Arias (github.com/KevinArce98). Repository: github.com/KevinArce98/excel-bridge.

## Evidence on Hand

- Real, published npm package `excel-bridge@2.0.0` (published to npm with provenance). The demo loads the published version live from jsDelivr and shows its figures: move the version pin and the figures together when a new version is published.
- Real benchmark (the performance page, `benchmarks/`): writing 50,000 rows × 10 columns, median of 5 runs, Node 24.19, Apple M4 — excel-bridge **560 ms / 2.41 MiB**, hucre 390 ms / 2.79 MiB, exceljs 1430 ms / 2.82 MiB, xlsx (SheetJS) 510 ms / 18.23 MiB uncompressed (580 ms / 6.26 MiB with `compression: true`). Reproducible via `pnpm run bench`. Reading 50,000 × 10 takes 270 ms in 2.0 against 1503 ms in 1.6.0 (`node --expose-gc benchmarks/bench-read.mjs`). Never claim "fastest".
- Real bundle-size measurements (the performance page, `benchmarks/size.mjs`): esbuild browser ESM bundles, min+gzip. Current build (measured 2026-12-05, esbuild 0.28.2): `ExcelWriter` **14.6 KB**, `createExcelWorkbookStream` 14.3 KB, `ExcelReader` 12.0 KB, `Workbook` 27.3 KB, `ExcelBridge` 27.4 KB, full import 40.9 KB (2.0.0 published: 12.9 / 9.9 / 22.0 / 25.8 for `ExcelWriter` / `ExcelReader` / `Workbook` / full import; published 1.6.0: 12.9 / 28.7 / 41.0 / 43.7). Others (2026-10-07): hucre 1.2.0 `writeXlsx` 41.6 KB and `XlsxStreamWriter` 12.1 KB, excelents 1.0.1 12.2 KB (reader and writer, no conditional formatting), SheetJS `utils` + `write` 95.8 KB, ExcelJS 272.1 KB. Reproducible via `pnpm run size`; show them with their method footnote and never say "smallest" without the qualifier.
- Real capability comparison table (the performance page) vs ExcelJS and SheetJS community edition.
- Real API surface (`src/index.ts`) and banner asset.
- **No** testimonials, named customers, download counts, or endorsements exist — these must not be fabricated. Dynamic badges (npm version and downloads) are the only live third-party numbers and should be linked, not hardcoded. Download counts follow releases, so they say little about use.

## Product Principles

- Lightweight over feature-maximalism: every feature must still earn a place in a front-end bundle.
- One API across browser and Node — never make the caller choose an environment-specific path.
- Typed everything; IntelliSense for every public export.
- Prove with real numbers and a working trial; never invent claims, customers, or benchmarks.
- Round-trips keep the features the library writes, and the docs say plainly what a load/edit/save drops.

## Accessibility & Inclusion

No product-specific standard was established. Baseline for this public page: full keyboard operability for the interactive demo, visible focus, WCAG-AA contrast on the dark ground, honored `prefers-reduced-motion`, and file-drop that also works via a standard file picker.
