# Session handoff

Updated 2026-12-14. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. The current inventory has 77 of 132 names absent and another 11 declarations with missing members.

## Last verified checkpoint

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
- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 128 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. No real browser or desktop Excel checks yet. See [setup](../README.md#local-verification).
- XLSX input and output and CSV output are buffered. CSV input parses chunks incrementally. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, real-browser checks and adopter data remain open.

## Resume here

Next cover ExcelJS style types and their XLSX representations. Lead owns core/style.ts, cell and axis inheritance, style table, readStyles, shared strings, public types, documentation and interoperability tests. Probe upstream border, protection, reading order, rotation, gradient and pattern syntax. Add test/extended-styles.test.mjs before implementation. Font worker owns only src/xlsx/font.ts and test/font-codec.test.mjs for reusable font and rich-run codecs. Fill worker owns only src/xlsx/fill.ts and test/fill-codec.test.mjs for the pattern, angle and path XML codec. Lead owns shared color validation and XML. Verify deduplication, invalid values, immutable copies and round trips with both reference readers. Keep style support distinct from sheet protection.
