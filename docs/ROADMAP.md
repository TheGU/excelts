# ExcelTS roadmap

Build a maintained TypeScript library that lets applications migrate from ExcelJS incrementally. Target the documented ExcelJS 4.4.0 API where practical. Measure compatibility with real workflows and typed examples. The completion target is every public ExcelJS 4.4.0 feature. Track gaps in [the workflow inventory](FEATURES.md) and [declaration report](API-GAPS.md).

Work top to bottom unless a production use case changes priorities. Record such decisions here. Each box is a testable outcome. Split large boxes into one-session tasks in the handoff. Milestones describe capability, without promising a release date.

## M0 · Establish a working foundation

- [x] Document the architecture, working agreement, roadmap and restart procedure.
- [x] Compile a strict TypeScript package from a clean checkout. Verify default and named imports, modern Node require, and the public type declarations.
- [x] Exercise sheet naming, keyed columns, sparse rows, A1 addresses and scalar cells through the public API. Check invalid operations leave the model usable.
- [x] Export a real multi-sheet XLSX through memory and Node file output. Verify values, types, order, names, widths, text escaping and blank handling with ExcelJS and an independent reader.
- [x] Automate repeatable checks and document unsupported behavior. Keep publishing disabled.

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
- [x] Open every workbook that ExcelJS 4.4.0 opens in the [sample corpus](ARCHITECTURE.md#acceptance-policy) and pass its own specs apart from documented exceptions.
- [x] Complete the outstanding workbook, grid, expression, style, annotation, validation, table, image, CSV, stream and distribution workflows in the feature inventory. Verify the public behavior and declarations of each feature. An audit of every open item on 2026-12-25 found 24 gaps. They are closed or listed as [differences](../README.md#differences-from-exceljs-440).
- [ ] Test migrations in consenting projects using sanitized fixtures. Record API differences, benchmarks and regressions.

**Exit** Published runtime and memory claims are reproducible and migration examples cover actual adopter needs.

## Full compatibility gate

- [x] Eliminate missing public exports and API members. Check overloads, type compatibility and runtime behavior separately. See the [declaration](API-GAPS.md) and [runtime](RUNTIME-GAPS.md) reports.
- [ ] Run the full public workflow inventory through reference comparisons, packaged consumers, independent readers and supported runtime targets. Reconcile every known deviation. Document any owner-approved exceptions explicitly. The checks ran on 2026-12-26. The owner has not yet approved the listed differences.
- [ ] Recheck dependencies, resource limits, unsupported input handling, migration notes and reproducible performance before claiming parity. Checked on 2026-12-26 with the higher default read limits. Open: the owner's decision on a faster XML parser.

## Release readiness

See the [current release checklist and local pilot instructions](RELEASE-READINESS.md). Before any npm release, confirm package naming and ownership, license and attribution, supported runtimes, security reporting, maintainer responsibilities, changelog, versioning and rollback procedure. Verify the packed artifact, CI, provenance and publishing permissions. Require explicit owner approval to remove the publish guard and release. Reserve 1.0 for a documented compatibility target validated by adopters.
