# Session handoff

Updated 2026-12-25. M0 through M3 are complete. The code of [M4](ROADMAP.md#m4--scale-and-broader-compatibility) is complete. What remains needs the owner. Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and state

Mirror the public features and declarations of ExcelJS 4.4.0. The [feature inventory](FEATURES.md) separates what neither library covers from deliberate differences. The README lists the [differences](../README.md#differences-from-exceljs-440). Follow the [acceptance policy](ARCHITECTURE.md#acceptance-policy) when a new input fails.

Work on 2026-12-25 started from a measurement. ExcelJS opened 1,082 of 1,084 sample workbooks, most of them saved by Excel, and ExcelTS opened 337. ExcelTS now opens the same 1,082 and saves them again without losing content that ExcelJS keeps. An audit of every open item in the feature inventory and three independent reviews followed. Their confirmed findings are fixed or documented:

- Reading skips unsupported records in the way ExcelJS does. Resource limits, archive checks, XML checks and cancellation did not change.
- Edits through merges, shared formulas and table rows resize them instead of failing.
- Loose JavaScript settings work where ExcelJS writes a valid file from them.
- Formulas keep their expression beside a hyperlink.
- Setting validation rules or merges in a loop no longer scans the whole sheet each time. The [loop benchmark](BENCHMARKS.md#rules-and-merges-set-in-a-loop) checks this.

## Last verified checkpoint

The library code is that of commit `9e8cd2c`. Later commits change only documents, tests and one benchmark. Linux x64, Node 22.13.0, 24.22.3 and 26.15.0, npm 10.9.9, TypeScript 7.0.2.

| Check                         | Result                                                                                                                                                                                                                        |
| ----------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Unit tests                    | 1,726 passed on each of the three Node versions                                                                                                                                                                               |
| Comparison with ExcelJS 4.4.0 | 314 scripts, 346 runs per Node version. All passed on Node 24 and 26. On Node 22 only the workflow inventory failed, because the generated page had been edited by hand. Its source was corrected and the script passed again |
| ExcelJS specs                 | 193 integration, one end-to-end and 136 document unit tests ran. The 14 listed differences failed as expected                                                                                                                 |
| Corpus                        | 1,084 files. Both libraries opened 1,082. No failed save, reload or stream                                                                                                                                                    |
| Re-save readback              | 1,081 copies compared through openpyxl 3.1.5 without unexpected loss. openpyxl cannot read three originals                                                                                                                    |
| `npm run verify:local`        | Passed on Node 24.22.3                                                                                                                                                                                                        |
| Packed consumers              | Node 22.13.0, 24.22.3 and 26.15.0 and five browser bundles in Chromium 159                                                                                                                                                    |
| Declarations                  | 26 consumer fixtures compile with TypeScript 5.9.3 against both libraries                                                                                                                                                     |
| Other readers                 | XlsxWriter input, image readback, LibreOffice 24.2.7.2 table and grid recalculation, Bluebird                                                                                                                                 |
| Stress and memory             | Both stress scripts passed. The six heap-limited benchmarks passed on all three versions                                                                                                                                      |
| Speed                         | Five alternating runs against `c12608b` showed no change beyond noise for building, writing and reading                                                                                                                       |
| Package                       | A build from a clean checkout of `755117c` equals the tested pilot. SHA-256 `26c8cebbc836734280f541fb337b3489a39ed90049a3388651d6a3d27d366a5e`                                                                                |
| `npm audit`                   | No known vulnerability on 2026-12-25                                                                                                                                                                                          |

## Reproduce

- `npm run check` for routine changes. `npm run verify:local` with openpyxl 3.1.5 on `python3` for XLSX changes. See [local verification](../README.md#local-verification) for the comparison, corpus, packed and optional reader checks.
- Run the unit tests on another Node version with its bin directory first on PATH. Node 22.13.0 uses `node --test --experimental-test-isolation=none test/*.test.mjs`. Later versions use `--test-isolation=none`.
- `sh test/compare-all.sh "$reference"` runs the comparison scripts one after another. They are independent, so several can run in parallel if each has its own `TMPDIR`.
- `compare-reader-model.mjs` and `compare-reader-model-inputs.mjs` fail about once in eight runs with `ENOENT` for `/tmp/tmp-*`. ExcelJS's own streaming reader removes a temporary file that it still reads. Run the script again.
- Chromium refuses its sandbox when it runs as root. Point `EXCELTS_CHROMIUM` at a wrapper outside the repository that adds `--no-sandbox`.
- Remove `lib` and `dist` before a build that follows deleted or renamed sources. Otherwise `npm run check:package` reports obsolete files.

## Not verified

- Desktop Excel. The unlisted error codes, a list rule without a formula, overlapping array formulas, the sheet name `history` in lower case, names such as `A1` and a workbook whose sheets are all hidden follow ExcelJS or the file format without a check in Excel.
- Firefox, Safari and Windows or macOS.
- Real migration projects. The sample files are public test workbooks.

## Remaining risks

- The default [read limits](READER.md#default-budgets) reject ordinary large workbooks. A 1.4 MB file with 260,000 cells exceeds `maxCells`, which ExcelJS opens. Callers can raise each limit.
- Streaming output starts at workbook commit. A server that streams a response can meet an idle timeout.
- Saving has no limits. A small hostile file can take long to save again.
- Dependencies have newer releases: zip.js 2.28.2, sax 2.0.0 and TypeScript 7.1.2. `npm audit` reports no known vulnerability in the locked versions.

## Active plan

The owner asked on 2026-12-25 to raise the default limits, questioned whether streaming works like ExcelJS, and asked to fix bugs and missing features that ExcelJS still has open.

1. **Limits.** Owner: limits worker, branch `wip/limits`. Files: `src/xlsx/reader/budget.ts`, `src/csv`, `src/core/worksheet.ts`, `src/stream/worksheet-reader.ts`, [READER](READER.md). Ordinary large workbooks open with default options in both readers and CSV. The time limit stops counting while a caller handles a row. A program that handled 50,000 rows slowly stopped at row 28,993 after ten seconds, and ExcelJS read them all. Accept when a workbook of 2.1 million cells opens by default, a slow consumer reads every row, hostile input still stops and work stays close to linear at the new ceilings.
2. **Live output.** Owner: streaming worker, branch `wip/live`. Files: `src/stream`, `src/platform/spool-node.ts`, `src/xlsx/write.ts`, [STREAMING](STREAMING.md). With 50,000 rows ExcelJS had delivered 1.97 of 2.00 MB before workbook commit and ExcelTS nothing. Rows of the first open sheet must reach the destination while the caller keeps committing. Later sheets wait in their spool, as in ExcelJS. Accept when the destination receives nearly all bytes before workbook commit, memory stays bounded behind a slow destination, and failures still stop the writer.
3. **ExcelJS backlog.** The triage of all 840 open issues and pull requests is complete. See [the results](EXCELJS-ISSUES.md). The lead checked five popular "already working" verdicts independently. Work packages, one owner and branch each, a failing test first:
   - `wip/pictures`: offsets in cells with their own size (894), `editAs` on sized pictures (2777), note shape ids (3070), rotation, alternative text, removal. In progress.
   - `wip/styles`: setting a format on a cell, row or column changes only that target (879 and ten duplicates). Editing a shared style object still changes everything that uses it. In progress.
   - `wip/links`: internal and range links, link fragments, sheet and defined names on load, mixed text and runs, CSV numbers. In progress.
   - `wip/rules`, after `wip/limits`: validations and rules stored in `x14` extensions (1900, 1767), other rule types (2178), leading `=` (1739), text lengths (2256, 2564), relative formulas merged across cells (2856), the hidden filter name (2778), `protect()` without arguments (2664).
   - `wip/formats`, after `wip/styles`: the workbook's own default font (816, 572), palette (1224), named styles (2830), locale date formats (2939), `quotePrefix` (2809), column widths beside a default (1884), Strict Open XML (2695), link appearance (1274).
   - `wip/tables`: tables without rows (1122), column width (1643), prefixes for newer functions (979), dynamic arrays (2942), workbook structure protection (1590), `columns.push` (377), ignored error marks (475).
   - `wip/speed`: a styled workbook of one million cells read in 6.6 s against 3.0 s in ExcelJS (one run each). Confirm, then find the cause.
   - Large features wait for the owner: charts, pivot tables and shapes, either kept on save or created; encrypted files; `.xls`; streaming in browsers; HTML text; rendering to PDF.
4. **Source review.** Owner: lead with three read-only reviewers. The owner asked on 2026-12-25 to confirm behavior from the ExcelJS 4.4.0 source instead of inferring it. The source is MIT licensed. Read it to settle how a feature works and why, then implement from the ExcelTS model and test both libraries. Do not copy code. If a substantial part is ever copied, add the ExcelJS copyright and license notice to the repository and the package. The review covers all of `lib` (about 19,700 lines) in three parts: document model, XLSX format, and streams with CSV. Accept when every file has been read and each confirmed difference is fixed or listed in the README.

First step of each item: reproduce the behavior in a small script against ExcelJS 4.4.0.

## Next action

Review and merge `wip/limits`, `wip/live` and `wip/pictures` (picture offsets, `editAs` on sized pictures, note shape ids, rotation, alternative text, removal). Then start the waiting packages and add the source review results here.
