# Session handoff

Updated 2026-12-14. M0 and M1 complete. Next milestone [M2, styles and richer exports](ROADMAP.md#m2--styles-and-richer-exports). Follow [AGENTS.md](../AGENTS.md) on resume. No hosted runs, publishing or destructive operations are needed.

## M2 work in progress

Dates and number formats passed local verification with ExcelJS and openpyxl. The date tests passed with TZ=UTC and TZ=Asia/Bangkok. ExcelTS writes serials 59 and 61 for February 28 and March 1, 1900. ExcelJS writes 60 and 61. Numeric 60 is available explicitly.

| Status      | Owner            | Files                                                  | Acceptance                                                                         |
| ----------- | ---------------- | ------------------------------------------------------ | ---------------------------------------------------------------------------------- |
| Complete    | Lead             | core/style.ts, cell.ts, xlsx/styles.ts and style tests | Immutable font, fill, alignment and number format records, deduplicated per export |
| Complete    | Reference worker | core/range.ts and test/range.test.mjs                  | Validated A1 rectangles and intersection helpers for dimensions and merges         |
| Complete    | Format worker    | core/views.ts and test/views.test.mjs                  | Validate immutable freeze pane settings and correct top-left cell                  |
| Complete    | Lead             | worksheet, row, XLSX integration                       | Test bounds, merged cells and frozen panes. Verify each step before committing     |
| Integrating | Lead             | Formula and hyperlink records, reader checks           | Explicit cached results and links, visual and independent checks                   |

## Next integration

Exercise formula objects with optional cached string, boolean, date and numeric results. Support explicit HTTP(S) and mailto links only. Keep plain strings inert. Implement in core cell/value helpers and XLSX worksheet and relationship serialization. Check XML escaping, readback and a styled report through LibreOffice headless.

## Last verified checkpoint

- The columns, rows, sheets and benchmark assignments were integrated and reviewed. See the [compatibility matrix](COMPATIBILITY.md) for each supported workflow and [architecture decisions](ARCHITECTURE.md) for mutation semantics.
- Node 24.22.3, npm 11.19.1, TypeScript 7.0.2. All 20 Node tests passed. `npm --offline run verify:local` included openpyxl 3.1.5. Both ExcelJS 4.4.0 workflows passed using the [isolated reference setup](../README.md#local-verification).
- [Packed consumer](../test/packed.sh) passed on Node 22.13.0, 24.22.3 and 26.15.0. esbuild 0.25.12 bundled the browser target without Node polyfills. The smoke test ran in a VM. [Benchmarks](BENCHMARKS.md) cover two export shapes in separate processes.
- No new package dependencies. GitHub Actions remains manual. The package is private pending explicit release approval.

## Open risks

- No desktop Excel, LibreOffice or real browser checks yet. Adopter workbooks have not been supplied. Use synthetic or approved sanitized fixtures.
- Buffered export blocks during compression. Iteration with `includeEmpty` can allocate many objects. Readers can interpret OOXML control escapes differently.
