# ExcelTS roadmap

## Current status

[ExcelTS 0.1.2](https://www.npmjs.com/package/@thegu/excelts/v/0.1.2) is available on npm and [GitHub](https://github.com/TheGU/excelts/releases/tag/v0.1.2). It includes the CommonJS support developed for 0.1.1 and the faster worksheet reader. See [unreleased changes](../CHANGELOG.md#unreleased) for work since that tag.

The library covers the main ExcelJS 4.4.0 workflows and adds [reporting features](#m5--features-beyond-exceljs). The [compatibility matrix](COMPATIBILITY.md) and [migration notes](GUIDE.md#differences-from-exceljs-440) describe differences in behavior, declarations and file preservation.

## Toward 1.0

The implementation is a candidate for a stable public API. The [release evidence](RELEASE-READINESS.md#current-evidence) covers automated checks. A 1.0 decision should also account for the behaviors applications rely on.

| Area to review    | Evidence to use                                                                                                                                             |
| ----------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Imports and types | [Public exports](API-GAPS.md), [Node runtime](RUNTIME-GAPS.md), documented browser and CommonJS entry points, and consumer compilation                      |
| File behavior     | [Read limits and errors](READER.md#default-budgets), [content preserved on save](READER.md#preservation-and-errors), and results from application templates |
| Streaming         | [Row lifetime, backpressure and cancellation](STREAMING.md) on the supported platforms                                                                      |
| Migration         | [Known differences](GUIDE.md#differences-from-exceljs-440), value comparisons and measured performance on adopter files                                     |

- [x] Compare public exports, declarations and runtime behavior. Keep intentional differences explicit in the guide.
- [x] Check bounded input, unsupported content, the installed package and the [runtime dependency tree](DEPENDENCIES.md).
- [x] Benchmark the same synthetic workbook against ExcelJS with every cell verified. [The measurements](BENCHMARKS.md#mixed-worksheet-imports) include timing ranges and peak memory.
- [ ] Repeat the migration trial on the original exports with application adapters enabled. Compare result hashes, wall time and peak memory under the application's deployment limits.
- [ ] Review the public API and documented differences with adopters before declaring 1.0. Keep application-specific compatibility behavior in the migration guidance.

## M0 · Establish a working foundation

- [x] Document the architecture, working agreement, roadmap and restart procedure.
- [x] Compile a strict TypeScript package from a clean checkout. Verify default and named imports, modern Node require, and the public type declarations.
- [x] Exercise sheet naming, keyed columns, sparse rows, A1 addresses and scalar cells through the public API. Check invalid operations leave the model usable.
- [x] Export a real multi-sheet XLSX through memory and Node file output. Verify values, types, order, names, widths, text escaping and blank handling with ExcelJS and an independent reader.
- [x] Automate repeatable checks and document unsupported behavior. Keep publishing separate from routine verification.

**Exit** A new contributor can reproduce the example, tests and compatibility checks from the repo alone. The example opens with both reference readers.

## M1 · Make the compatibility contract explicit

- [x] Build a [workflow matrix](COMPATIBILITY.md) from public examples. Add sanitized adopter usage when supplied. For each operation list input, expected behavior, upstream version, test path, support level and intentional differences.
- [x] Expand the differential suite with column access, row replacement, ranges, iteration and sheet removal. Start with one workflow per change. Test behavior before adding an API.
- [x] Implement common scalar export workflows that the matrix prioritizes. Include limits, mutation semantics and TypeScript usage. Publish a [reproducible baseline](BENCHMARKS.md) for time, peak memory and output size on dense and sparse sheets.
- [x] Verify browser bundling without Node polyfills, consumer types in a clean project, and supported Node releases from the packed artifact.

**Exit** Every supported workflow has a reproducible test. Known deviations and runtime support are visible to users. Benchmark commands and input sizes are recorded.

## M2 · Styles and richer exports

- [x] Add number formats and dates with explicit tests for both date systems, the 1900 leap-year boundary and time zones.
- [x] Add immutable style records, worksheet dimensions, merged cells and freeze panes in separate changes. Test deduplication and accidental shared mutations.
- [x] Define explicit types for formulas with cached values and for hyperlinks. Never infer a formula from a plain string. Document how recalculation works.

**Exit** Representative formatted reports open correctly in independent readers. Check repair warnings and visual layout in Excel or LibreOffice and record the application version used. See [verification results](COMPATIBILITY.md#reproduce).

## M3 · Bounded XLSX reading

Start with the [reader design and acceptance checks](READER.md).

- [x] Write a threat model and choose maintained ZIP and XML readers. Document limits for compressed and expanded data, entries, depth, relationships, cells, strings and runtime. Enforce limits during processing.
- [x] Add bounded input, relationship resolution and typed parse failures. Avoid external resource access. Test malformed or unsupported content with small controlled fixtures.
- [x] Support reading the M1 and M2 subsets and compare round trips semantically. Document unknown-part handling and any data-loss risk before enabling editing.

**Exit** Input handling meets documented resource bounds and passes compatibility, negative and fuzz regression suites. Unsupported content has an explicit policy.

## M4 · Scale and broader compatibility

- [x] [Plan streaming](STREAMING.md) around backpressure, cancellation, cleanup and measured peak memory. [Validate on large generated workbooks](BENCHMARKS.md).
- [x] Run the [sample corpus](RELEASE-READINESS.md#current-evidence) and upstream specs without unexpected differences. Reject the known sample missing its workbook part.
- [x] Complete the outstanding workbook, grid, expression, style, annotation, validation, table, image, CSV, stream and distribution workflows in the feature inventory. Verify the public behavior and declarations of each feature. An audit of every open item on 2026-12-25 found 24 gaps. They are closed or listed as [differences](GUIDE.md#differences-from-exceljs-440).
- [ ] Test migrations in consenting projects using sanitized fixtures. Record API differences, benchmarks and regressions. The first trial led to [a mixed worksheet benchmark](BENCHMARKS.md#mixed-worksheet-imports). A repeat with the original application is still open.

**Exit** Published runtime and memory claims are reproducible and migration examples cover actual adopter needs.

## M5 · Features beyond ExcelJS

These features are available in the published package. The [guide](GUIDE.md) contains usage examples.

- [x] Multi-level column headers ([#36](https://github.com/TheGU/excelts/issues/36)) and column widths in table definitions ([#37](https://github.com/TheGU/excelts/issues/37)).
- [x] Sorting rows ([#38](https://github.com/TheGU/excelts/issues/38)).
- [x] Workbook protection ([#29](https://github.com/TheGU/excelts/issues/29)), hidden error marks ([#35](https://github.com/TheGU/excelts/issues/35)) and the link look ([#24](https://github.com/TheGU/excelts/issues/24)).
- [x] Note size, picture rotation, alternative text and removal ([#31](https://github.com/TheGU/excelts/issues/31), [#32](https://github.com/TheGU/excelts/issues/32)).
- [x] Keep charts, shapes and pivot tables on save, and move references with rows and columns ([#22](https://github.com/TheGU/excelts/issues/22), [#25](https://github.com/TheGU/excelts/issues/25)).
- [x] Pictures in headers and footers ([#33](https://github.com/TheGU/excelts/issues/33)).
- [x] Pictures in cells and encrypted files ([#34](https://github.com/TheGU/excelts/issues/34), [#30](https://github.com/TheGU/excelts/issues/30)).
- [x] Create charts, shapes, text boxes and pivot tables ([#23](https://github.com/TheGU/excelts/issues/23), [#26](https://github.com/TheGU/excelts/issues/26), [#27](https://github.com/TheGU/excelts/issues/27)).
- [x] Streaming in the browser ([#28](https://github.com/TheGU/excelts/issues/28)).

**Exit** The [feature inventory](FEATURES.md) links examples and automated checks. See [verification limits](HANDOFF.md#not-verified) for desktop coverage. The migration guide lists intentional differences from ExcelJS.

## Release readiness

Use the [release steps](RELEASE-READINESS.md#release-steps) for a verified commit on `main`. The [handoff](HANDOFF.md#active-plan) tracks current maintenance. The [changelog](../CHANGELOG.md) separates unreleased work from published versions.
