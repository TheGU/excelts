# Session handoff

Updated 2026-12-20. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. All 132 upstream declaration names and scanned members are present, including common type alias properties. [Node runtime comparison](RUNTIME-GAPS.md) found no missing top-level or streaming namespace exports. All compared prototype names are present, including inherited Node listener methods. Signatures and behavioral differences remain under review.

## Last verified checkpoint

- [CSV output](COMPATIBILITY.md#csv) matches the observed UTF-8 bytes for buffer, stream and file writes, including BOM and encoding labels. The worker probe initially found 18 differences. Lead review corrected the BOM option location and added error timing assertions. Run `node test/compare-csv-encoding.mjs "$prefix"` for all 30 cases. Local tests verify that invalid file labels fail before touching a file. The 528-file archive passed Node 22, 24, 26, VM and Chromium checks and a byte-identical clean offline rebuild.

- [Reader events](STREAMING.md#reader) cover the 15 inherited Node methods on workbook and worksheet readers. The reviewed worker probe first failed at setMaxListeners and now passes with both libraries. Run `node test/compare-reader-events.mjs "$prefix"`. Regression tests cover callback receivers, listener identity, symbols, reentry, removal, limits, hyperlink events and error handling. Packed Node 22, 24, 26, VM and Chromium passed with 528 files. EventEmitter inheritance and static helpers remain separate questions.

- [WorksheetWriter.stream](STREAMING.md) accepts complete UTF-8 XML rows through the bounded row decoder, releases committed rows and signals zipped then finish. The paired ExcelJS check and openpyxl readback of the last XML row after 3,000 ordinary rows passed. Packed Node 22, 24, 26, VM and Chromium checks passed with 528 files. Arbitrary XML and a readable StreamBuf remain unsupported.

- [Parser reconciliation](COMPATIBILITY.md#intermediate-records) resolves trusted intermediate records on both adapters. Run `node test/compare-reconcile.mjs "$prefix"` to intercept real ExcelJS 4.4.0 records in memory. Lead review added assertions on linked tables, cell comments, formats and formula masters. Local tests cover broken references, limits, abort and rollback. Packed Node 22, 24, 26, VM and Chromium passed with 523 files. Keep unverified behavior in FEATURES.md.

- [Core document metadata](COMPATIBILITY.md#workbook-properties-and-ownership) now survives document, model, part and streaming writer workflows. The reference workbook previously lost language, revision and contentStatus on ExcelTS import. Numeric revisions now match in both directions with ExcelJS and openpyxl. Significant leading zeros and text revisions are retained intentionally. All packed runtimes passed with 513 files.

- [Individual package writers](COMPATIBILITY.md#individual-package-writers) cover prepareModel and 13 add methods on Workbook and ModelContainer. The reviewed comparison now parses XML entities and cross-loads both complete archives. Reproduce with `node test/compare-part-writers.mjs "$prefix"`. Openpyxl reads the assembled pictures, note and table. Verified 513 packed files on Node 22, 24, 26, VM and Chromium. Runtime scan now reports only Xlsx.reconcile and WorksheetWriter.stream by name. Prepared models have deliberate differences in internal data, default theme and support for filename images.

- [Pending input](READER.md) now respects the read deadline and abort signal. Both new tests first stalled for the full 1,500 ms test timeout. They passed after sharing input handling for document reads and XML parts. Packed Node 22, 24 and 26 destroyed the pending input on timeout. Chromium cancelled the web stream and released its reader lock. Custom iterators can still ignore a return request. A clean export of the index with offline npm ci and a fresh build produced a byte-identical copy of the tested private 508-file package. See [release readiness](RELEASE-READINESS.md).

- [Workbook name hyperlinks](COMPATIBILITY.md#internal-workbook-links) fixed an import failure for #Item.Price reproduced with ExcelJS 4.4.0. Verified both directions, openpyxl location input and readback, forward references, streaming and packed Chromium. Strict address validation remains in force. The packed 508-file archive passed all three Node versions and the browser checks.

- [Standalone XML readers](COMPATIBILITY.md#standalone-xml-parts) for workbook, shared string and relationship records passed the reviewed paired probe with ExcelJS 4.4.0. Reproduce with `node test/compare-parts.mjs "$prefix"`. Local tests cover quotas, cancellation and split UTF-8 on both adapters. Packed Node and Chromium checks passed with 503 files. Runtime scan still lists 15 internal XLSX writer and reconciliation methods and the worksheet writer stream getter. These are separate from the declared surface.

- [Streaming media](STREAMING.md) can be staged before sheets and between rows. Repeated calls include each image once, then reject after commit. Unlike the reference, addMedia resolves without exposing an archive handle. Two new tests cover placement, snapshots, failures and cleanup. ExcelJS recovered background media bytes in both directions. The independent openpyxl image check verified PNG contents and anchor positions. The 498-file private package passed Node 22, 24, 26 and Chromium checks.

- [TypeScript migration fixtures](COMPATIBILITY.md#typescript-migration-fixtures) caught 15 default import namespace errors. The public entry now exports the same module namespace for default and named consumers. Four unchanged fixtures compiled against both declarations using TypeScript 5.9.3 with library checking and against the installed tarball using 7.0.2. Run `node test/consumer-compatibility.mjs "$prefix" "$compiler"`. The isolated `node test/promise-provider.mjs "$prefix"` check also passed with Bluebird 3.4.7. Updated packed artifact contains 498 files with the extra public API module. Keep the artifact private.

- [Release readiness](RELEASE-READINESS.md) now includes a local pilot workflow. The new pack check first rejected all four obsolete compiler files. After a clean rebuild it verified exactly 493 files and the packed runtime matrix passed. Reproduce with EXCELTS_PACK_OUT set to an unused filename. This environment used a writable npm cache for offline dry runs. No dependencies changed. npm audit --omit=dev reported zero known production vulnerabilities on 2026-12-19. Trivy and its local database were unavailable.

- [Internal workbook links](COMPATIBILITY.md#internal-workbook-links) passed local, ExcelJS, openpyxl, streaming and packaged runtime checks. Cell links preserve tooltips ExcelJS drops during import. The subsequent clean package verification covers the new XML code.

- [README section inventory](WORKFLOWS.md) tracks 116 headings and 99 fenced blocks from the published reference. `CHECK_INVENTORY=1 node test/workflow-inventory.mjs "$prefix"` checks exact reproduction, classification and linked test files. Evidence links are leads for further work. They do not demonstrate every example.

- [Matrix splices and table models](COMPATIBILITY.md#runtime-table-and-named-matrix-edits) passed comparison, local and packed checks. Both generated inventories include these surfaces. The runtime report now includes CellMatrix. Keep the two statistical totals code differences visible.

- [Runtime exports and types](COMPATIBILITY.md#runtime-exports-and-types) passed ExcelJS probes, both generated reports and packed tests. The lead reclaimed range implementation after the worker identified upstream visitor order. The improved scan exposed a RowValues mismatch. Detached arrays are editable and null input clears keyed rows. Node Buffer outputs share storage when sliced. ModelContainer validates snapshots. Promise configuration is documented upstream but absent in its Node build.

- [Node streaming input](STREAMING.md#reader) passed file, byte stream, cleanup, limit, sparse row, event and early-return tests, plus openpyxl and [paired ExcelJS probes](../test/compare-stream-reader.mjs). The lead fixed the input worker’s file bounds and deadline handling, finished the comparison script and added shared formula retention. The [long and wide benchmarks](BENCHMARKS.md#streaming-reads) verified each value with raised limits for synthetic input. Reader modes and resource limits are documented separately.

- [Node WorkbookWriter](STREAMING.md) passed ExcelJS transfers, openpyxl, local and packed checks. The lead corrected spool buffering and partial writes, aligned the tests with the public namespace, fixed ZIP descriptor flags and verified ES2022 consumer declarations. [Benchmarks](BENCHMARKS.md) include a 500,000-row export and full openpyxl readback of 100,000 rows.

- [Direct links and lifecycle](COMPATIBILITY.md#cell-and-row-lifecycle) passed local and packed checks. Lead corrected the test worker's assumption about releasing a reference on the follower. The comparison checks reference counts on the master, ignoreStyle and unmerge. Buffered commit retains data.

- [Theme import, edit and clearing](READER.md#workbook-themes) passed with ExcelJS, openpyxl and local package checks. ExcelTS rebuilds standalone DrawingML, strips vendor extension lists and rejects relationship-bearing themes. The default theme budget is 1 MiB.

- [Worksheet and workbook models](COMPATIBILITY.md#worksheet-and-workbook-models) passed local replacement, rollback, ExcelJS transfer in both directions, openpyxl and packed checks. Emit both merges and mergeCells for the different upstream getter and setter. Imported models accept only embedded images. Theme preservation is covered separately.

- [Cell and row models](COMPATIBILITY.md#cell-and-row-models) passed model transfers in both directions with ExcelJS, openpyxl readback and package checks. Lead reclaimed the worker test scope and added detached mutation, invalid assignment, sparse rows, shared and array formulas and merge cases.

- [Named matrices](COMPATIBILITY.md#defined-names) passed direct and packaged consumer checks, including sparse lookups on a million-row range and XLSX persistence. Low-level array views are detached. ExcelJS point records were compared before its range traversal added internal markers.

- [Editable dimensions](COMPATIBILITY.md#editable-dimensions) passed reference and package checks. Stored rectangles remain immutable. The new snapshot supports the declared decode overloads, expansion, qualified addresses and containment.

- [CSV transform and header types](COMPATIBILITY.md#csv) passed the worker tests and nine ExcelJS comparison cases. Lead corrected null-result behavior against the reference and added own-property projection, stable keys, skipped rows and promise rejection checks.

- [Selective worksheet import](READER.md#selective-worksheet-import) passed the local matrix. The reader still enforces XML, row and cell budgets when skipping sheetData. ExcelJS matched the subset comparison, and openpyxl input exercised the redundant filter name.

- [Buffered write options](COMPATIBILITY.md#xlsx-write-options) passed the worker tests after lead corrected the expected minimal date format and added ZIP method and empty string checks. Both readers verified inline strings and dates.

- [Images](COMPATIBILITY.md#images) support workbook media, sheet backgrounds, fractional and pixel placement and links. Lead reviewed the anchor worker and corrected default dimensions and tiny grid sizes. `python3 test/image-readback.py` with Pillow 13.0.0 verified PNG bytes across an openpyxl edit. The Chromium fixture includes a picture, note and table.

- [Notes](COMPATIBILITY.md#cell-notes) passed with rich and plain text, margins, positioning, deletion and sparse movement. ExcelJS agreed on populated cells. openpyxl verified blank notes and author preservation on edit.

- [Tables](COMPATIBILITY.md#tables) passed creation, edit, relocation, formula, multiple sheet, limit and both reader checks. Lead corrected worker XML handling of hidden filter buttons, headers, autoFilter ranges and custom totals. An openpyxl-created table was edited and reloaded with its styles and additional row.

- [Worksheet protection](COMPATIBILITY.md#worksheet-protection) passed password, permission, rollback, cancellation, ExcelJS and openpyxl checks. The opt-in real browser check in test/packed.sh serves the tarball bundle and test/browser.html on an offline localhost origin. Direct file URLs were blocked in this environment.

- Color scales, standard and extended icon sets and data bars passed the ExcelJS 4.4.0 comparison. openpyxl checks the standard fallback and discards extensions. The reader charges both standard and x14 markup to conditional budgets and rejects mismatched links. See [coverage](COMPATIBILITY.md#conditional-formatting).

- [Standard conditional rules](COMPATIBILITY.md#conditional-formatting) passed in both directions with ExcelJS, including differential styles. The lead integrated and checked the time rule worker's ten formulas. Missing differential references and excessive rule counts roll back on import.

- [Extended styles](COMPATIBILITY.md#extended-styles) cover fonts, rich runs, borders, alignment, cell protection and gradients. The lead implemented the missing font codec, integrated the fill worker output, corrected its parser test and added independent checks. Shared immutable gradients avoid expanding repeated stops on load.

- [Grid editing](COMPATIBILITY.md#grid-editing) covers sparse splice, insert, duplication, style modes and named range movement. After reviewing the worker range transform the lead changed clipping to reject lost coordinates and tested rollback.

- [Merge options](COMPATIBILITY.md#merge-options) passed reference readback in both directions. The lead corrected the worker test expectations for optional sheet names, styles after unmerge and the deliberate rejection of destructive merges.

- [Shared and array formulas](COMPATIBILITY.md#formula-groups) passed both directions with ExcelJS 4.4.0. The lead reviewed the worker translator and bounded its token scanning. openpyxl checks translated expressions and cached values.

- CSV files, byte and text streams, maps, dates, quoting and rollback passed the local suite and the Node and browser package checks. See [differences](COMPATIBILITY.md#csv). The worker date implementation was incomplete. Lead replaced it with fixed-token parsing and tested UTC, Asia/Bangkok and America/New_York. Python csv independently checked a round trip.

- Workbook-level named cells and ranges passed with sparse lookups, rename, removal and XLSX round trips. Both references and the packed consumer matrix passed. See [known limitations](COMPATIBILITY.md#defined-names).

- Cell and range validation passed the full local suite, ExcelJS and openpyxl. See [limits and differences](COMPATIBILITY.md#data-validation).

- Integrated worksheet display controls, headers and footers, and filter ranges. The local suite and two reference libraries passed. Page setup, titles, print areas and row breaks also passed the package matrix and a two-page LibreOfficeDev PDF check. See [display and print coverage](COMPATIBILITY.md#worksheet-display-and-filtering).

- Column value assignment and iteration, multi-row headers, key editing, inherited style snapshots, outlines, tab color and hidden rows and columns passed the local matrix. Model-only column definitions do not persist through XLSX.

- Verified worksheet ownership, renaming, visibility, workbook metadata, window settings and recalculation controls. Both worker codecs were reviewed and integrated. See [property coverage](COMPATIBILITY.md#workbook-properties-and-ownership).

- M4 value and grid subset passed. Includes typed errors, rich strings, enum exports, cell accessors, bulk rows, sparse queries and range helpers. See [differences](COMPATIBILITY.md#cell-values-and-sparse-queries).

- M3 adds transactional XLSX loading from bytes, files and async iterables, and buffered writable output. See [limits, dependencies and preservation risks](READER.md). Earlier worker scopes have been integrated and reviewed.
- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 263 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. All three Node versions also passed packed streaming writer and reader checks. Headless Chromium 156.0.8078.79 passed XLSX, CSV, formula, style, data bar and password checks in the offline Playwright 1.62.0 fixture. Desktop Excel is untested. See [setup](../README.md#local-verification).
- Document XLSX input and output and CSV output are buffered. CSV input parses chunks incrementally. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, broader browser coverage and adopter data remain open.

## Resume here

The lead owns src/csv/dates.ts and test/csv-dates.test.mjs. Probe the isolated ExcelJS 4.4.0 dateFormat and dateFormats workflows, then test short years, variable-width fields, English month and weekday names, 12-hour clocks, meridiems and numeric offsets. Keep strict calendar checks, the current default formats, input bounds and time-zone behavior. Verify public CSV read and write with synthetic dates under UTC and America/New_York. The comparison worker owns only test/compare-csv-dates.mjs, covering reference-only and paired public workflows. Keep npm private and Actions manual.
