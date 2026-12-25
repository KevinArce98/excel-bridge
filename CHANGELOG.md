# [3.1.0](https://github.com/KevinArce98/excel-bridge/compare/v3.0.0...v3.1.0) (2026-12-25)

### Features

* replace fflate with an own ZIP and DEFLATE codec ([1df1bdb](https://github.com/KevinArce98/excel-bridge/commit/1df1bdbbbfbbd909dac034907a25b334ce385913))

# [3.1.0-rc.1](https://github.com/KevinArce98/excel-bridge/compare/v3.0.0...v3.1.0-rc.1) (2026-12-25)

### Features

* replace fflate with an own ZIP and DEFLATE codec ([1df1bdb](https://github.com/KevinArce98/excel-bridge/commit/1df1bdbbbfbbd909dac034907a25b334ce385913))

# [3.0.0](https://github.com/KevinArce98/excel-bridge/compare/v2.2.0...v3.0.0) (2026-12-24)

### Bug Fixes

* always ship the worker script types ([6a9e003](https://github.com/KevinArce98/excel-bridge/commit/6a9e003716c1ee75d5104d258c07e508d0c9c1dd))
* build relationship part paths without a backtracking regex ([179bbbe](https://github.com/KevinArce98/excel-bridge/commit/179bbbe54699b22e8342e3ee15a39f2b1c49e200))
* **deps:** update fflate and the toolchain, drop Node.js 20 ([59ea39d](https://github.com/KevinArce98/excel-bridge/commit/59ea39d1b52197fd69bd6b19545f7d7e5d52620e))
* remove slow patterns from the chart and ODS formula code ([ecb3942](https://github.com/KevinArce98/excel-bridge/commit/ecb3942bd456b055cd424315e94714e62681d995))

### Features

* add charts, pivot tables, .xlsb, ODS, .xls writing and a worker entry ([c355168](https://github.com/KevinArce98/excel-bridge/commit/c355168105a869b14cff6e155b7de2919b8b4f5e))
* close the main feature gaps with ExcelJS and SheetJS ([926c1ec](https://github.com/KevinArce98/excel-bridge/commit/926c1ec95219e9eb915935626f1c6865cee7fdd2))
* compress the streaming writer with native CompressionStream ([eaa3905](https://github.com/KevinArce98/excel-bridge/commit/eaa39053c2318cfc36247a52799510baea60ce05))

### BREAKING CHANGES

* createExcelWorkbookStream needs CompressionStream with
  "deflate-raw". Without it, the stream throws an ExcelBridgeError with
  code UNSUPPORTED before it reads a row; use ExcelWriter there.
* **deps:** Node.js 20 is no longer supported; engines is
  `^22.13.0 || >=24`. A forged ZIP part size throws INVALID_FILE instead of
  LIMIT_EXCEEDED. See UPGRADING.md.

# [3.0.0-rc.1](https://github.com/KevinArce98/excel-bridge/compare/v2.3.0-rc.1...v3.0.0-rc.1) (2026-12-21)

### Bug Fixes

* always ship the worker script types ([6a9e003](https://github.com/KevinArce98/excel-bridge/commit/6a9e003716c1ee75d5104d258c07e508d0c9c1dd))
* **deps:** update fflate and the toolchain, drop Node.js 20 ([59ea39d](https://github.com/KevinArce98/excel-bridge/commit/59ea39d1b52197fd69bd6b19545f7d7e5d52620e))
* remove slow patterns from the chart and ODS formula code ([ecb3942](https://github.com/KevinArce98/excel-bridge/commit/ecb3942bd456b055cd424315e94714e62681d995))

### Features

* add charts, pivot tables, .xlsb, ODS, .xls writing and a worker entry ([c355168](https://github.com/KevinArce98/excel-bridge/commit/c355168105a869b14cff6e155b7de2919b8b4f5e))
* compress the streaming writer with native CompressionStream ([eaa3905](https://github.com/KevinArce98/excel-bridge/commit/eaa39053c2318cfc36247a52799510baea60ce05))

### BREAKING CHANGES

* createExcelWorkbookStream needs CompressionStream with
  "deflate-raw". Without it, the stream throws an ExcelBridgeError with
  code UNSUPPORTED before it reads a row; use ExcelWriter there.
* **deps:** Node.js 20 is no longer supported; engines is
  `^22.13.0 || >=24`. A forged ZIP part size throws INVALID_FILE instead of
  LIMIT_EXCEEDED. See UPGRADING.md.

# [2.3.0-rc.1](https://github.com/KevinArce98/excel-bridge/compare/v2.2.0...v2.3.0-rc.1) (2026-12-21)


### Bug Fixes

* build relationship part paths without a backtracking regex ([179bbbe](https://github.com/KevinArce98/excel-bridge/commit/179bbbe54699b22e8342e3ee15a39f2b1c49e200))


### Features

* close the main feature gaps with ExcelJS and SheetJS ([926c1ec](https://github.com/KevinArce98/excel-bridge/commit/926c1ec95219e9eb915935626f1c6865cee7fdd2))

# [2.2.0](https://github.com/KevinArce98/excel-bridge/compare/v2.1.0...v2.2.0) (2026-12-17)


### Features

* **reader:** add streamSheetRows to read a sheet row by row ([c0720a0](https://github.com/KevinArce98/excel-bridge/commit/c0720a00cf9a6b2af083840139df948df3d99b3a))


### Reverts

* undo the 2.2.0-rc.1 release commit that npm rejected ([87046e3](https://github.com/KevinArce98/excel-bridge/commit/87046e38c0755523849253ace1047ded720edfb7))

# [2.2.0-rc.1](https://github.com/KevinArce98/excel-bridge/compare/v2.1.0...v2.2.0-rc.1) (2026-12-17)


### Features

* **reader:** add streamSheetRows to read a sheet row by row ([c0720a0](https://github.com/KevinArce98/excel-bridge/commit/c0720a00cf9a6b2af083840139df948df3d99b3a))


### Reverts

* undo the 2.2.0-rc.1 release commit that npm rejected ([87046e3](https://github.com/KevinArce98/excel-bridge/commit/87046e38c0755523849253ace1047ded720edfb7))

# [2.1.0](https://github.com/KevinArce98/excel-bridge/compare/v2.0.1...v2.1.0) (2026-12-05)


### Bug Fixes

* address CodeQL alerts and first-run CI failures ([9df4809](https://github.com/KevinArce98/excel-bridge/commit/9df48099d6939b8068e4af5523ebe0834786815a))
* address review findings in the 2.1 branch ([2773c89](https://github.com/KevinArce98/excel-bridge/commit/2773c8980168f33de6e2329e36dfbeedcc42dae1))


### Features

* add sheet view, printing, images, templates, schema import and CSV ([d657f1c](https://github.com/KevinArce98/excel-bridge/commit/d657f1c20d06b57c46bdb93b0f38cc397b262d37))
* make sheet view, page setup, defined names and images opt-in ([fd6a432](https://github.com/KevinArce98/excel-bridge/commit/fd6a4328c657d5ce93ad9c5d6f54080e4770c523))

## [2.0.1](https://github.com/KevinArce98/excel-bridge/compare/v2.0.0...v2.0.1) (2026-12-05)


### Bug Fixes

* correct date, sheet and style misreads and reject invalid writer input ([014337b](https://github.com/KevinArce98/excel-bridge/commit/014337badaccf2299b1be45cb3a6f41d4c809034))

# [2.0.0](https://github.com/KevinArce98/excel-bridge/compare/v1.6.0...v2.0.0) (2026-10-29)


### Bug Fixes

* tighten the 2.0 code after the review ([bfa4f12](https://github.com/KevinArce98/excel-bridge/commit/bfa4f12daf6340344f66ba8aaabb337fad5cc474))


### Features

* add typed errors, reader limits, rows as objects and delivery helpers ([437c2df](https://github.com/KevinArce98/excel-bridge/commit/437c2df6cb90cf6b7b7fdf14f7525d93fd1da7ab))
* **reader:** fix four misreads, reserve History, cap sheets and add the next channel ([e33edd5](https://github.com/KevinArce98/excel-bridge/commit/e33edd588ace25868ac6869b6a241e31fd767cd6))
* **reader:** replace fast-xml-parser with a small XML tokenizer ([e8d2f97](https://github.com/KevinArce98/excel-bridge/commit/e8d2f97f0380299ebef358ad6975e3577889656e))
* treat strings as text, type parsed cells and slim the public API ([baba1f2](https://github.com/KevinArce98/excel-bridge/commit/baba1f2163d1463d355f71049c21d12db1ed6e1f))


### BREAKING CHANGES

* **reader:** `new ExcelReader()` refuses a workbook with more than 1,000
sheets with LIMIT_EXCEEDED; pass `maxSheets: Infinity` to read it. A sheet named
`History`, in any case, is rejected with INVALID_INPUT.
* **reader:** the reader is stricter. A mismatched or unclosed tag, an
unquoted attribute and a document that ends early throw INVALID_FILE where
1.x read what it could, a part with a DOCTYPE or in UTF-16 is rejected, and a
malformed docProps part is skipped. See UPGRADING.md.
* strings starting with `=` are written as text. Replace
`'=SUM(A1:A3)'` with `{ formula: 'SUM(A1:A3)' }`; `{ formula }` writes the
same bytes in 1.6. `ParsedSheet.data` is indexed by row index and has holes
for rows without cells, `ParsedCell` and `CellStyle` change shape, the
low-level exports and `CellValidation.options` are removed, and
`Workbook.getCellValue` returns objects for loaded formulas and errors. See
UPGRADING.md.

# [2.0.0-rc.1](https://github.com/KevinArce98/excel-bridge/compare/v1.6.0...v2.0.0-rc.1) (2026-10-08)


### Bug Fixes

* tighten the 2.0 code after the review ([bfa4f12](https://github.com/KevinArce98/excel-bridge/commit/bfa4f12daf6340344f66ba8aaabb337fad5cc474))


### Features

* add typed errors, reader limits, rows as objects and delivery helpers ([437c2df](https://github.com/KevinArce98/excel-bridge/commit/437c2df6cb90cf6b7b7fdf14f7525d93fd1da7ab))
* **reader:** fix four misreads, reserve History, cap sheets and add the next channel ([e33edd5](https://github.com/KevinArce98/excel-bridge/commit/e33edd588ace25868ac6869b6a241e31fd767cd6))
* **reader:** replace fast-xml-parser with a small XML tokenizer ([e8d2f97](https://github.com/KevinArce98/excel-bridge/commit/e8d2f97f0380299ebef358ad6975e3577889656e))
* treat strings as text, type parsed cells and slim the public API ([baba1f2](https://github.com/KevinArce98/excel-bridge/commit/baba1f2163d1463d355f71049c21d12db1ed6e1f))


### BREAKING CHANGES

* **reader:** `new ExcelReader()` refuses a workbook with more than 1,000
sheets with LIMIT_EXCEEDED; pass `maxSheets: Infinity` to read it. A sheet named
`History`, in any case, is rejected with INVALID_INPUT.
* **reader:** the reader is stricter. A mismatched or unclosed tag, an
unquoted attribute and a document that ends early throw INVALID_FILE where
1.x read what it could, a part with a DOCTYPE or in UTF-16 is rejected, and a
malformed docProps part is skipped. See UPGRADING.md.
* strings starting with `=` are written as text. Replace
`'=SUM(A1:A3)'` with `{ formula: 'SUM(A1:A3)' }`; `{ formula }` writes the
same bytes in 1.6. `ParsedSheet.data` is indexed by row index and has holes
for rows without cells, `ParsedCell` and `CellStyle` change shape, the
low-level exports and `CellValidation.options` are removed, and
`Workbook.getCellValue` returns objects for loaded formulas and errors. See
UPGRADING.md.

# [1.6.0](https://github.com/KevinArce98/excel-bridge/compare/v1.5.0...v1.6.0) (2026-10-08)


### Features

* add per-side borders, cell objects, row layout and styles on dates ([4f6227d](https://github.com/KevinArce98/excel-bridge/commit/4f6227dd5f053e407377759122204141610615f6))

# [1.5.0](https://github.com/KevinArce98/excel-bridge/compare/v1.4.0...v1.5.0) (2026-10-08)


### Bug Fixes

* **ci:** keep the release gate working with npm 12 ([9b257c7](https://github.com/KevinArce98/excel-bridge/commit/9b257c770d5686057483780c3b2fa5c8c8a7905f))
* **package:** resolve ESM types correctly and check the package in CI ([d789fef](https://github.com/KevinArce98/excel-bridge/commit/d789fefe9149ff853524c90b91f5f457340dd36f))
* **reader:** bound grid references, column ranges and zip inflation ([7f7d866](https://github.com/KevinArce98/excel-bridge/commit/7f7d8668150eb5a978759853275955c28488939f))
* **workbook:** keep rows, validations, number formats and sheet visibility on save ([2675051](https://github.com/KevinArce98/excel-bridge/commit/26750510a9577e8e15ec21a6a792140f0b9c216c))
* **writer:** reject input that produces files other tools cannot open ([69e7ed5](https://github.com/KevinArce98/excel-bridge/commit/69e7ed57e20c1dd1b86127632caf1b1446760cef))


### Features

* **workbook:** rename sheets and read error cells, and fix review findings ([8a5941d](https://github.com/KevinArce98/excel-bridge/commit/8a5941d08cb1edd756494831a4b3444704c7349a))


### Performance Improvements

* **writer:** visit only the populated rows of sparse sheets ([ec5e60e](https://github.com/KevinArce98/excel-bridge/commit/ec5e60e1c09b07e791f0f17c9af73b654e7c3a31))

# [1.4.0](https://github.com/KevinArce98/excel-bridge/compare/v1.3.0...v1.4.0) (2026-09-25)


### Bug Fixes

* **reader:** keep number-like cell text exact ([3b11239](https://github.com/KevinArce98/excel-bridge/commit/3b11239ed1dd33f6a1f3747261eabf727a99561e))
* **writer:** escape user-supplied attribute values ([f3e843b](https://github.com/KevinArce98/excel-bridge/commit/f3e843b580eb0273beb41523b3ef5edbe0e12edb))


### Features

* add autoFilter and hyperlinks ([a1b3750](https://github.com/KevinArce98/excel-bridge/commit/a1b3750e7e125370fe84a19d362bbd45648c3b13))

# [1.3.0](https://github.com/KevinArce98/excel-bridge/compare/v1.2.0...v1.3.0) (2026-08-29)


### Bug Fixes

* **writer:** emit worksheet and workbook elements in schema order ([b9743af](https://github.com/KevinArce98/excel-bridge/commit/b9743afeddbe51fa0cfa2d1e23ecd5a49ce3544c))


### Features

* **reader:** parse conditional formatting rules ([3648a42](https://github.com/KevinArce98/excel-bridge/commit/3648a421ea07d37c751b9e50b9f4eff8d236761e))
* **writer:** support whole, decimal, textLength and date validations ([4039317](https://github.com/KevinArce98/excel-bridge/commit/40393171c1ce916a09cc6fba6237e13929d564ba))

# [1.2.0](https://github.com/KevinArce98/excel-bridge/compare/v1.1.0...v1.2.0) (2026-08-29)


### Features

* **reader:** read back cell styles, layout and document metadata ([fab3d47](https://github.com/KevinArce98/excel-bridge/commit/fab3d478fbe3d51dc6095570b6ae41864fb2214b))
* **types:** add conditional formatting types ([fea3a9b](https://github.com/KevinArce98/excel-bridge/commit/fea3a9bf4588a5052557581d42167159b1d08785))
* **workbook:** add high-level Workbook API ([3b37058](https://github.com/KevinArce98/excel-bridge/commit/3b3705816e1921845477ab97c34af197d28c5e89)), closes [hi#level](https://github.com/hi/issues/level)
* **writer:** add streaming workbook writer ([d0787d9](https://github.com/KevinArce98/excel-bridge/commit/d0787d9ff2a2a138a8b7fd5bba45deb96720dc19))
* **writer:** conditional formats, explicit column widths and docProps ([3162ac7](https://github.com/KevinArce98/excel-bridge/commit/3162ac7df974aad39fdce15a1388389e2d575e38))

# Changelog

All notable changes to this project are documented here. The format is based on
[Keep a Changelog](https://keepachangelog.com/) and this project adheres to
[Semantic Versioning](https://semver.org/).

## [1.1.0] - 2026-06-24

### Added
- **Shared strings (opt-in)** — `new ExcelWriter({ sharedStrings: true })` writes a
  shared-strings table instead of inline strings, reducing size for repeated text.
- **Extended cell styles** — `italic`, `underline`, `fontSize`, `fontName`, `align`,
  `verticalAlign`, `wrapText`, and custom `numberFormat` on `CellStyle`.
- **`CellValue` type** — the public writer API is now typed as `CellValue[][]`
  (`string | number | boolean | Date | null | undefined`) instead of `any[][]`.
- **Formula reading** — `ParsedCell.formula` exposes a cell's formula expression.
- **Date reading** — date-formatted cells are returned as `Date` objects with
  `type: 'date'`.

### Fixed
- **External file reading** — worksheets are now resolved through their relationship
  ids (`workbook.xml.rels`) instead of assuming `sheet{sheetId}.xml`, so files
  produced by Excel and other libraries load correctly.
- **Sparse rows** — cells are placed by their real column index, keeping columns
  aligned when a row omits empty cells.
- **Date timezone drift** — serial conversion now uses UTC calendar math, so dates
  round-trip to exact midnight instead of drifting by historical timezone offsets.
- **Formula cells** — no longer emit a misleading cached `<v>0</v>`; `fullCalcOnLoad`
  makes Excel recalculate on open.
- **Invalid XML characters** — control characters are stripped to prevent corrupt files.
- **`validateExcelStructure`** — accepts any worksheet part name, not only `sheet1.xml`.

### Changed
- Consolidated duplicate `CellStyle` / `CellValidation` definitions into
  `src/core/types.ts`.
- Added a `prepublishOnly` script (runs tests and build) and a `test:run` script.
