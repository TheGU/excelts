# Session handoff

Updated 2026-12-14. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. The current inventory has 94 of 132 names absent and another 11 declarations with missing members.

## Last verified checkpoint

- Integrated worksheet display controls, headers and footers, and filter ranges. The local suite and two reference libraries passed. The previous packed check covered the column checkpoint. Rerun the package matrix with page setup.

- Column value assignment and iteration, multi-row headers, key editing, inherited style snapshots, outlines, tab color and hidden rows and columns passed the local matrix. Model-only column definitions do not persist through XLSX.

- Verified worksheet ownership, renaming, visibility, workbook metadata, window settings and recalculation controls. Both worker codecs were reviewed and integrated. See [property coverage](COMPATIBILITY.md#workbook-properties-and-ownership).

- M4 value and grid subset passed. Includes typed errors, rich strings, enum exports, cell accessors, bulk rows, sparse queries and range helpers. See [differences](COMPATIBILITY.md#cell-values-and-sparse-queries).

- M3 adds transactional XLSX loading from bytes, files and async iterables, and buffered writable output. See [limits, dependencies and preservation risks](READER.md). Earlier worker scopes have been integrated and reviewed.
- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 86 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. No real browser or desktop Excel checks yet. See [setup](../README.md#local-verification).
- Inputs and outputs are buffered. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, real-browser checks and adopter data remain open.

## Resume here

Lead now owns src/core/page-setup.ts, test/page-setup.test.mjs, worksheet codecs and src/xlsx/print-names.ts. First verify the ExcelJS default page settings, then add tests and implement page layout, manual row breaks, print areas and repeat titles, including sheet names with apostrophes. Openpyxl emits a reserved local name for a filter. The importer checks this against the worksheet range. Other defined names remain open. The header/footer worker finished and its output was reviewed. The page worker stopped before creating files. No workers need to be resumed.
