# Session handoff

Updated 2026-12-20. M0 through M3 implemented. Active milestone [M4, broader compatibility](ROADMAP.md#m4--scale-and-broader-compatibility). Read [AGENTS.md](../AGENTS.md). Keep routine checks local, Actions manual and publishing disabled.

## Objective and evidence

Mirror the complete ExcelJS 4.4.0 public feature set and declarations. See the [workflow inventory](FEATURES.md), [generated gaps](API-GAPS.md) and [tested behaviors](COMPATIBILITY.md). Names are only a starting point. Track unsupported behavior and missing overloads even when a declaration exists. All 132 upstream declaration names and scanned members are present, including common type alias properties. [Node runtime comparison](RUNTIME-GAPS.md) found no missing top-level or streaming namespace exports. All compared prototype names are present, including inherited Node listener methods. Signatures and behavioral differences remain under review.

## Last verified checkpoint

- [Primitive arguments](API-GAPS.md#primitive-call-probes) cover 122 generated calls. The initial eight differences reduced to six after supporting an explicitly undefined or optional column for string addresses. All remaining cases can pass a numeric row with no column, which throws in both runtimes. The existing guard is retained and the declaration difference stays open. All 294 tests, six shared consumers, reference checks, independent readers and packed runtime checks passed. A clean offline build reproduced the 528-file archive, SHA-256 `cd857779f7dcbeeacd527b46f643c33c4414e5b16ed1da1fbc0657023ad3f903`.

- [Class constructors and async iterators](API-GAPS.md#constructors-namespace-functions-and-asynchronous-iterators) now have eight argument-count checks including config.setValue. Two new anchor tests failed before support for optional, standalone positions. The reviewed [constructor fixture](../test/consumers/constructors.mts) compiled against both packages. Only this packed fixture requires the pinned Node types for its streams. The other packed fixtures still compile without Node globals. Both ExcelJS directions, openpyxl offsets and the packed runtime matrix passed. A clean offline build reproduced the 528-file archive, SHA-256 `cca32b99cd5d434b38e6d78bed313985c5715b90fe6655fb2eaa5fdb8162e236`.

- [Declaration values](API-GAPS.md#declaration-values) cover 44 constants and finite strings across 10 aliases and 63 properties. A temporary declaration copy with an altered PaperSize.A4 and removed veryHidden produced both expected warnings. All 60 table themes and null survived both readers. The type and reader now reject unsupported names. The full local checks and packed matrix passed. A clean offline build reproduced the 528-file archive, SHA-256 `1a2183243aafe99e40a9e5e4d4ba60b4f9d3a3282e4dc55d7abebf79c20083d3`.

- [Visual rules](COMPATIBILITY.md#conditional-formatting) retain four independent data bar colors and custom icon families. ExcelJS overwrites explicit IDs, while ExcelTS uses positional defaults and preserves supplied IDs. The reviewed worker fixture checks the standard fallback, x14 IDs, xm:sqref, color order and mixed icons. All 290 tests, both ExcelJS directions, packed Node 22, 24, 26, VM and Chromium passed. A clean offline build reproduced the 528-file archive, SHA-256 `81de43aea074d7d4207b0596c6f8efbac50ed22fcdc3a2b56cf1608f046caf26`.

- [Path gradients](COMPATIBILITY.md#extended-styles) now preserve independent edges and explicit zeros. The worker’s openpyxl fixture first recovered 0.1 and 0.2 for right and bottom instead of 0.8 and 0.9. The reviewed fixture now checks style identity and stop positions after editing an unrelated cell. It runs in verify:local. All 286 tests, both ExcelJS directions and packed Node 22, 24, 26, VM and Chromium passed. A clean offline build reproduced the 528-file archive, SHA-256 `dbd80135d9793449e5c523a170bc64854f2dc7c8242d2d930801cd1f907d2483`.

- [Argument counts](API-GAPS.md#callable-member-checks) now cover 774 callable members. A strict TypeScript probe reproduced four differences. The optional name in `DefinedNames.add` now works in both readers and the installed package. Its fallback is confined to the public call. The first scan also identified the formatter and reader differences described above. Other signature differences are outside the scope of this scan.
  Previous verified changes and limitations are in [tested behaviors](COMPATIBILITY.md), [streaming](STREAMING.md), [reader policy](READER.md), [benchmarks](BENCHMARKS.md) and Git history. Keep the newest checkpoints here and move lasting findings into the relevant topic document.

## Verification baseline

- Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2. All 294 tests passed with `node --test --test-isolation=none test/*.test.mjs`. `npm --offline run verify:local` passed including openpyxl 3.1.5 input, edit and readback. `node test/compare.mjs "$prefix"` passed against isolated ExcelJS 4.4.0. Reproduce the API report with the instructions in API-GAPS.md.
- Packed Node 22.13.0, 24.22.3 and 26.15.0 plus a browser-like VM using esbuild 0.25.12 passed buffered load and export. All three Node versions also passed packed streaming writer and reader checks. Headless Chromium 156.0.8078.79 passed XLSX, CSV, formula, style, data bar and password checks in the offline Playwright 1.62.0 fixture. Desktop Excel is untested. See [setup](../README.md#local-verification).
- Document XLSX input and output and CSV output are buffered. CSV input parses chunks incrementally. Timeout and cancellation are cooperative. Some metadata and formatting are discarded during re-export. Extra security review, performance measurements, broader browser coverage and adopter data remain open.

## Resume here

The lead owns scalar return checks. Probe getBackgroundImageId with no background, one background and two consecutive assignments before and after both readers. ExcelJS declares a string but its code selects the first image ID and ExcelTS stores the latest. Determine what actually survives export, then record the runtime differences and fix any supported case with tests. Extend the generated checks in test/primitive-calls.mjs and test/api-inventory.mjs to include zero-argument scalar return types and compare assignments in the consumer direction. Keep Actions manual and publishing disabled.
