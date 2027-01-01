# Changelog

Versions follow [Semantic Versioning](https://semver.org). Before 1.0, a minor version can change the API.

## Unreleased

- Updated `@zip.js/zip.js` from 2.27.0 to 2.33.0. The [runtime dependency tree](docs/DEPENDENCIES.md) still contains three packages.
- Refreshed migration guidance, compatibility evidence and the roadmap for 1.0.

## [0.1.2](https://github.com/TheGU/excelts/releases/tag/v0.1.2)

Published to [npm](https://www.npmjs.com/package/@thegu/excelts/v/0.1.2) on 2027-01-01. Includes the 0.1.1 CommonJS changes.

- Faster XLSX imports for rows of numbers, dates, booleans and shared strings. The document and streaming readers keep the same limits and value handling. See [the benchmark](docs/BENCHMARKS.md#mixed-worksheet-imports).
- Updated the XML parser to sax 2.0.1. Unbound namespace prefixes such as `constructor` are now rejected as malformed XML even when preserving markup. Large attributes still use the configured tag length limit.

## 0.1.1

Included in 0.1.2 without a separate npm release.

- Jest 28 and later load the package without settings. The package has a CommonJS file for tools that cannot `require` an ES module. Node.js and bundlers use the same files as before. For the `jsdom` environment see [the guide](docs/GUIDE.md#test-with-jest).

## 0.1.0

The first npm release, published on 2026-12-30.

- Documents and streams in XLSX and CSV with the API of ExcelJS 4.4.0. The guide lists the [differences](docs/GUIDE.md#differences-from-exceljs-440).
- Headers above several columns, column widths in table definitions, and `sortRows`.
- Charts, shapes, text boxes and pivot tables. Those of a loaded file are kept.
- Pictures in cells, headers and footers, with rotation and alternative text.
- Files with a password, workbook protection and hidden error marks.
- `adjustReferences`, which moves formulas and ranges with inserted or deleted rows and columns.
- Streaming reads and writes in the browser.
