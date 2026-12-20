# Session handoff

Updated 2026-12-20. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. All 132 upstream declaration names and scanned members are present, including common type alias properties. [Node runtime comparison](RUNTIME-GAPS.md) found no missing top-level or streaming namespace exports. All compared prototype names are present, including inherited Node listener methods. Signatures and behavioral differences remain under review.

## Last verified checkpoint

- [Grid lookups](COMPATIBILITY.md#cell-values-and-sparse-queries) now accept decimal strings in both coordinates. Both readers preserve identity after a paired transfer. Numeric column keys take precedence over string labels, and invalid coordinates leave the sparse grid untouched. Five migration fixtures compiled against both declarations. All 282 tests, local comparisons, Python and packed Node 22, 24, 26, VM and Chromium passed. The clean offline build reproduced the 528-file archive with SHA-256 `b5b9734988342655ee6c921beeca6cb53f1a1ba49dd7ab5ca7a8535b9ccd9ed8`.

- [CSV cancellation](COMPATIBILITY.md#csv) interrupts pending reads, preserves the abort reason and releases sources without attaching a partial sheet. Three stalled reads hit their 1,500 ms test timeouts before this fix. The shared stream cleanup path passed CSV and XLSX tests, all comparisons, independent readback and packaged Node 22, 24, 26, VM and Chromium checks.

- [CSV parsing](COMPATIBILITY.md#csv) handles whitespace outside quoted cells, adjacent quote escapes, comments and skipLines on complete records. The reviewed worker probe runs in process after confirming the ExcelJS errors are catchable. Run `node test/compare-csv-parser.mjs "$prefix"` for 19 matches and six intentional differences. Byte-boundary regressions, the independent Python CSV round trip, the full local suite and packed Node 22, 24, 26, VM and Chromium checks passed.

- The [formatter transform fixture](../test/consumers/csv.mts) now compiles against both declaration sets. Named formatters support direct calls and callbacks. Inline options and CsvWriteOptions retain contextual callback types and one-argument asynchronous transforms. The paired runtime probe verifies the number of arguments passed and the resulting bytes. All 270 tests, inventory checks, paired comparisons and packed Node 22, 24, 26, VM and Chromium passed. The two remaining argument-count differences are upstream reader getters.

- [Argument counts](API-GAPS.md#callable-member-checks) now cover 774 callable members. A strict TypeScript probe reproduced four differences. The optional name in `DefinedNames.add` now works in both readers and the installed package. Its fallback is confined to the public call. The first scan also identified the formatter and reader differences described above. Other signature differences are outside the scope of this scan.
  Previous verified changes and limitations are in [tested behaviors](COMPATIBILITY.md), [streaming](STREAMING.md), [reader policy](READER.md), [benchmarks](BENCHMARKS.md) and Git history. Keep the newest checkpoints here and move lasting findings into the relevant topic document.

## Verification baseline

- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 282 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. All three Node versions also passed packed streaming writer and reader checks. Headless Chromium 156.0.8078.79 passed XLSX, CSV, formula, style, data bar and password checks in the offline Playwright 1.62.0 fixture. Desktop Excel is untested. See [setup](../README.md#local-verification).
- Document XLSX input and output and CSV output are buffered. CSV input parses chunks incrementally. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, broader browser coverage and adopter data remain open.

## Resume here

The lead owns src/core/style.ts, src/xlsx/fill.ts, style tests, type tests and the package checks. Probe an openpyxl path gradient with unequal left, right, top and bottom. The current writer copies the left and top values into the opposite edges and the reader discards those edges. Preserve independent edge values, retain the existing ExcelJS-compatible two-value center API, validate limits, compare paired imports, and verify the edited workbook with openpyxl. The readback worker owns only test/gradient-readback.py. Verify the current loss with the independent Python fixture before implementation. Keep Actions manual and npm private.
