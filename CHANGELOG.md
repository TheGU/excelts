# Changelog

Versions follow [Semantic Versioning](https://semver.org). Before 1.0, a minor version can change the API.

## 0.1.0

The first release.

- Documents and streams in XLSX and CSV with the API of ExcelJS 4.4.0. The guide lists the [differences](docs/GUIDE.md#differences-from-exceljs-440).
- Headers above several columns, column widths in table definitions, and `sortRows`.
- Charts, shapes, text boxes and pivot tables. Those of a loaded file are kept.
- Pictures in cells, headers and footers, with rotation and alternative text.
- Files with a password, workbook protection and hidden error marks.
- `adjustReferences`, which moves formulas and ranges with inserted or deleted rows and columns.
- Streaming reads and writes in the browser.
