# Session handoff

Updated 2026-12-14. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. The M3 inventory has 114 of 132 names absent and another 12 declarations with missing members.

## Last verified checkpoint

- M3 adds transactional XLSX loading from bytes, files and async iterables, and buffered writable output. See [limits, dependencies and preservation risks](READER.md). Earlier worker scopes have been integrated and reviewed.
- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 62 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. No real browser or desktop Excel checks yet. See [setup](../README.md#local-verification).
- Inputs and outputs are buffered. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, real-browser checks and adopter data remain open.

## Resume here

Start M4 with the public value types. Lead owns src/core/value.ts, cell.ts, src/index.ts, XLSX codecs and test/value-types.test.mjs. First compare ExcelJS type, text, formula result, error and rich-text behavior on synthetic cells. Implement explicit errors, rich strings and enum exports, then prove model and XLSX round trips with both libraries. Preserve the distinction between a literal string and a formula. Keep the next steps for grid editing, styles, CSV, incremental streaming and remaining workflow groups visible in FEATURES.md.
