# Session handoff

Updated 2026-12-20. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. All 132 upstream declaration names and scanned members are present, including common type alias properties. [Node runtime comparison](RUNTIME-GAPS.md) found no missing top-level or streaming namespace exports. All compared prototype names are present, including inherited Node listener methods. Signatures and behavioral differences remain under review.

## Last verified checkpoint

- [CSV cancellation](COMPATIBILITY.md#csv) interrupts pending reads, preserves the abort reason and releases sources without attaching a partial sheet. Three stalled reads hit their 1,500 ms test timeouts before this fix. The shared stream cleanup path passed CSV and XLSX tests, all comparisons, independent readback and packaged Node 22, 24, 26, VM and Chromium checks.

- [CSV parsing](COMPATIBILITY.md#csv) handles whitespace outside quoted cells, adjacent quote escapes, comments and skipLines on complete records. The reviewed worker probe runs in process after confirming the ExcelJS errors are catchable. Run `node test/compare-csv-parser.mjs "$prefix"` for 19 matches and six intentional differences. Byte-boundary regressions, the independent Python CSV round trip, the full local suite and packed Node 22, 24, 26, VM and Chromium checks passed.

- The [formatter transform fixture](../test/consumers/csv.mts) now compiles against both declaration sets. Named formatters support direct calls and callbacks. Inline options and CsvWriteOptions retain contextual callback types and one-argument asynchronous transforms. The paired runtime probe verifies the number of arguments passed and the resulting bytes. All 270 tests, inventory checks, paired comparisons and packed Node 22, 24, 26, VM and Chromium passed. The two remaining argument-count differences are upstream reader getters.

- [Argument counts](API-GAPS.md#callable-member-checks) now cover 774 callable members. A strict TypeScript probe reproduced four differences. The optional name in `DefinedNames.add` now works in both readers and the installed package. Its fallback is confined to the public call. The first scan also identified the formatter and reader differences described above. Other signature differences are outside the scope of this scan.
- The 270-test pilot passed five strict migration fixtures, both readers, all local comparisons, Node 22, 24, 26, VM and Chromium. A clean offline build from the index reproduced the 528-file package byte for byte. SHA-256 is `f7e61ff23195fe0abfff70372df2c5aa047da860f49b8cb08f7ce403f106b53c`. The package remains private and provisional.

- [Five migration fixtures](COMPATIBILITY.md#typescript-migration-fixtures) compiled against both libraries with strict TypeScript 5.9.3 and against a fresh ExcelTS installation with TypeScript 7.0.2. Reproduce with `node test/consumer-compatibility.mjs "$prefix" "$compiler"` and the packed checks in README. The latest fixture covers CSV settings, maps, dates, buffer output and shared formula overloads. The second packed run with that fixture produced the same 528-file archive as the clean offline rebuild.

- [Shared formulas](COMPATIBILITY.md#formula-groups) shift whole axes and preserve 3D sheet identifiers. ExcelJS left axes fixed and shifted the first sheet when its name resembled a cell. ExcelTS follows the openpyxl result. Paired transfers retain the shared master, link and result. All 269 tests passed. The separate openpyxl readback step passed too. The 528-file pilot passed packed Node, VM, Chromium and a byte-identical clean offline rebuild.

- [Custom CSV dates](COMPATIBILITY.md#csv) support English names, the two-digit year pivot, variable widths, 12-hour clocks, weekdays and compact offsets. Lead review added the DST gap, noon, short years and summer dates to the worker comparison. Run `TZ=America/New_York node test/compare-csv-dates.mjs "$prefix"` and repeat for UTC and Asia/Kathmandu. All three passed against ExcelJS. The 528-file pilot passed packed Node, VM, Chromium and byte-identical clean offline rebuild checks. No runtime dependencies were added.

- [CSV output](COMPATIBILITY.md#csv) matches the observed UTF-8 bytes for buffer, stream and file writes, including BOM and encoding labels. The worker probe initially found 18 differences. Lead review corrected the BOM option location and added error timing assertions. Run `node test/compare-csv-encoding.mjs "$prefix"` for all 30 cases. Local tests verify that invalid file labels fail before touching a file. The 528-file archive passed Node 22, 24, 26, VM and Chromium checks and a byte-identical clean offline rebuild.

- [Reader events](STREAMING.md#reader) cover the 15 inherited Node methods on workbook and worksheet readers. The reviewed worker probe first failed at setMaxListeners and now passes with both libraries. Run `node test/compare-reader-events.mjs "$prefix"`. Regression tests cover callback receivers, listener identity, symbols, reentry, removal, limits, hyperlink events and error handling. Packed Node 22, 24, 26, VM and Chromium passed with 528 files. EventEmitter inheritance and static helpers remain separate questions.

- [WorksheetWriter.stream](STREAMING.md) accepts complete UTF-8 XML rows through the bounded row decoder, releases committed rows and signals zipped then finish. The paired ExcelJS check and openpyxl readback of the last XML row after 3,000 ordinary rows passed. Packed Node 22, 24, 26, VM and Chromium checks passed with 528 files. Arbitrary XML and a readable StreamBuf remain unsupported.

Previous verified changes and limitations are in [tested behaviors](COMPATIBILITY.md), [streaming](STREAMING.md), [reader policy](READER.md), [benchmarks](BENCHMARKS.md) and Git history. Keep the newest checkpoints here and move lasting findings into the relevant topic document.

## Verification baseline

- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 280 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. All three Node versions also passed packed streaming writer and reader checks. Headless Chromium 156.0.8078.79 passed XLSX, CSV, formula, style, data bar and password checks in the offline Playwright 1.62.0 fixture. Desktop Excel is untested. See [setup](../README.md#local-verification).
- Document XLSX input and output and CSV output are buffered. CSV input parses chunks incrementally. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, broader browser coverage and adopter data remain open.

## Resume here

The lead owns src/core/worksheet.ts, test/grid.test.mjs, the paired check and docs. Isolated ExcelJS accepts decimal strings as row and column coordinates in getCell and findCell. Check identity with A1 addresses across reloads and reject invalid coordinates before allocating a row. Keep existing column key precedence and A1 behavior. Verify the same migration fixture on both declaration sets and the installed tarball. Keep Actions manual and publishing disabled.
