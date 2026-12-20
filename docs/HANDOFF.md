# Session handoff

Updated 2026-12-20. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. All 132 upstream declaration names and scanned members are present, including common type alias properties. [Node runtime comparison](RUNTIME-GAPS.md) found no missing top-level or streaming namespace exports. All compared prototype names are present, including inherited Node listener methods. Signatures and behavioral differences remain under review.

## Last verified checkpoint

- [Declaration values](API-GAPS.md#declaration-values) cover 44 constants and finite strings across 10 aliases and 63 properties. A temporary declaration copy with an altered PaperSize.A4 and removed veryHidden produced both expected warnings. All 60 table themes and null survived both readers. The type and reader now reject unsupported names. The full local checks and packed matrix passed. A clean offline build reproduced the 528-file archive, SHA-256 `1a2183243aafe99e40a9e5e4d4ba60b4f9d3a3282e4dc55d7abebf79c20083d3`.

- [Visual rules](COMPATIBILITY.md#conditional-formatting) retain four independent data bar colors and custom icon families. ExcelJS overwrites explicit IDs, while ExcelTS uses positional defaults and preserves supplied IDs. The reviewed worker fixture checks the standard fallback, x14 IDs, xm:sqref, color order and mixed icons. All 290 tests, both ExcelJS directions, packed Node 22, 24, 26, VM and Chromium passed. A clean offline build reproduced the 528-file archive, SHA-256 `81de43aea074d7d4207b0596c6f8efbac50ed22fcdc3a2b56cf1608f046caf26`.

- [Path gradients](COMPATIBILITY.md#extended-styles) now preserve independent edges and explicit zeros. The worker’s openpyxl fixture first recovered 0.1 and 0.2 for right and bottom instead of 0.8 and 0.9. The reviewed fixture now checks style identity and stop positions after editing an unrelated cell. It runs in verify:local. All 286 tests, both ExcelJS directions and packed Node 22, 24, 26, VM and Chromium passed. A clean offline build reproduced the 528-file archive, SHA-256 `dbd80135d9793449e5c523a170bc64854f2dc7c8242d2d930801cd1f907d2483`.

- [Grid lookups](COMPATIBILITY.md#cell-values-and-sparse-queries) now accept decimal strings in both coordinates. Both readers preserve identity after a paired transfer. Numeric column keys take precedence over string labels, and invalid coordinates leave the sparse grid untouched. Five migration fixtures compiled against both declarations. All 282 tests, local comparisons, Python and packed Node 22, 24, 26, VM and Chromium passed. The clean offline build reproduced the 528-file archive with SHA-256 `b5b9734988342655ee6c921beeca6cb53f1a1ba49dd7ab5ca7a8535b9ccd9ed8`.

- [CSV cancellation](COMPATIBILITY.md#csv) interrupts pending reads, preserves the abort reason and releases sources without attaching a partial sheet. Three stalled reads hit their 1,500 ms test timeouts before this fix. The shared stream cleanup path passed CSV and XLSX tests, all comparisons, independent readback and packaged Node 22, 24, 26, VM and Chromium checks.

- [CSV parsing](COMPATIBILITY.md#csv) handles whitespace outside quoted cells, adjacent quote escapes, comments and skipLines on complete records. The reviewed worker probe runs in process after confirming the ExcelJS errors are catchable. Run `node test/compare-csv-parser.mjs "$prefix"` for 19 matches and six intentional differences. Byte-boundary regressions, the independent Python CSV round trip, the full local suite and packed Node 22, 24, 26, VM and Chromium checks passed.

- The [formatter transform fixture](../test/consumers/csv.mts) now compiles against both declaration sets. Named formatters support direct calls and callbacks. Inline options and CsvWriteOptions retain contextual callback types and one-argument asynchronous transforms. The paired runtime probe verifies the number of arguments passed and the resulting bytes. All 270 tests, inventory checks, paired comparisons and packed Node 22, 24, 26, VM and Chromium passed. The two remaining argument-count differences are upstream reader getters.

- [Argument counts](API-GAPS.md#callable-member-checks) now cover 774 callable members. A strict TypeScript probe reproduced four differences. The optional name in `DefinedNames.add` now works in both readers and the installed package. Its fallback is confined to the public call. The first scan also identified the formatter and reader differences described above. Other signature differences are outside the scope of this scan.
  Previous verified changes and limitations are in [tested behaviors](COMPATIBILITY.md), [streaming](STREAMING.md), [reader policy](READER.md), [benchmarks](BENCHMARKS.md) and Git history. Keep the newest checkpoints here and move lasting findings into the relevant topic document.

## Verification baseline

- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 292 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. All three Node versions also passed packed streaming writer and reader checks. Headless Chromium 156.0.8078.79 passed XLSX, CSV, formula, style, data bar and password checks in the offline Playwright 1.62.0 fixture. Desktop Excel is untested. See [setup](../README.md#local-verification).
- Document XLSX input and output and CSV output are buffered. CSV input parses chunks incrementally. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, broader browser coverage and adopter data remain open.

## Resume here

The lead owns class constructor and async iterator coverage in test/api-inventory.mjs. Probe the ExcelJS public Anchor declaration and actual runtime export before editing src/core/anchor.ts. ExcelJS declares an optional model, ExcelTS currently requires a worksheet and coordinates. Preserve existing worksheet-relative behavior and support the declared call forms with regression and migration tests. Keep Actions manual and publishing disabled.
