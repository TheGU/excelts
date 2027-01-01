# Session handoff

Updated 2027-01-01. Start with [AGENTS.md](../AGENTS.md), the [roadmap](ROADMAP.md) and [release readiness](RELEASE-READINESS.md). Keep routine checks local and GitHub Actions manual.

## Objective and state

ExcelTS targets the public API and documented behavior of ExcelJS 4.4.0. The [feature inventory](FEATURES.md), [migration guide](GUIDE.md#differences-from-exceljs-440) and [acceptance policy](ARCHITECTURE.md#acceptance-policy) explain where behavior differs. M0 through M3 and the M5 features are complete. The remaining M4 work is validation in an adopter application.

## Active plan

### Dependency and documentation review · 2027-01-01

The lead owns this update to the package files, dependency checks and documentation. Baseline `68e401a` passed `npm run check` on Node 24.22.3 with 2,366 tests. Separate clean npm installs showed [three runtime packages in ExcelTS and 193 in ExcelJS](DEPENDENCIES.md), including transitive copies. The manifest check now verifies the locked production tree.

The development checkout uses zip.js 2.33.0. The [archive probe](../test/probes/zip.mjs) produced identical results before and after the update. The 1,112-workbook corpus and separate large streaming sample matched the release results below. Packed consumers passed on Node 22.13.0, 24.22.3 and 26.15.1, plus five browser bundles in a VM and Chromium 156. The updated lockfile has no known npm advisories. No runtime package was outdated at review time.

The updated checkout passed `npm run verify:local` with all 2,366 tests on Node 24.22.3, all 349 ExcelJS comparison and inventory runs and the upstream spec check with only the same 23 documented differences. The npm release and the updated local archive both passed `test/installed.mjs`. The updated archive read every expected value in the 1.95 million cell benchmark. XlsxWriter input and openpyxl image readback also passed.

The zip.js update is unreleased. Review it through a pull request to `main`. Keep the 0.1.2 tag intact and choose a new version for the next release.

## Last verified checkpoint

[0.1.2](https://github.com/TheGU/excelts/releases/tag/v0.1.2) was tagged on 2026-12-31 and published to [npm](https://www.npmjs.com/package/@thegu/excelts/v/0.1.2) on 2027-01-01. Its commit `68e401a` directly follows `043dde3`, the 0.1.1 work for Jest. There was no separate 0.1.1 release. The npm SHA-1 matches the tested archive, `1d86de0d01178e9482443e8241c70baafc5f711a`. A clean rebuild of the tag produced the same bytes.

- `npm run verify:local` passed on Node 24.22.3, npm 11.19.1, Linux x64.
  All 2,366 tests passed without skips on Node 22.13.0, 24.22.3 and 26.15.1.
  Two listener timeout tests needed a rerun with fewer competing processes.
- All 349 comparisons and inventory checks passed against ExcelJS 4.4.0.
  All 26 consumer fixtures compiled against both libraries with TypeScript 5.9.3.
  On rerun without the other comparison suites, the 330 upstream specs had
  only the 23 expected differences. XlsxWriter and openpyxl checks passed.
- An offline clean install and `test/packed.sh` verified 980 package files,
  2,837,906 compressed bytes. Five bundles passed in a VM and Chromium 156.
  The installed code matched the checkout byte for byte. `test/installed.mjs`
  passed on all three Linux runtimes. Windows and desktop Excel were unavailable.
- `npm audit` reported no known vulnerabilities. The npm registry now lists the verified version as latest.
  SHA-256 of `thegu-excelts-0.1.2.tgz` is
  `19836be18c0d726ac21c7ebe55b3931514e15ee348d992cf077a5700adf96e28`.

The corpus at ExcelJS v4.4.0 and XlsxWriter `ce14035` had 1,112 eligible files.
Each library opened 1,110. The only file ExcelJS opened and ExcelTS rejected
was the expected `missing-bits.xlsx`. There were no unexpected streaming,
save or reload failures. A separate stream of the excluded `huge.xlsx` yielded
150,002 nonempty rows in both libraries.

The [installed package comparison](BENCHMARKS.md#mixed-worksheet-imports)
verified every value in all 18 runs. The median XLSX time fell from 21.196 s
to 8.392 s. ExcelJS took 9.232 s. The optimized version still needs a run in the original application.

## Reproduce

- `npm run check` for routine changes. `npm run verify:local` with openpyxl 3.1.5 on `python3` for XLSX changes. See [local verification](../CONTRIBUTING.md#local-verification) for the comparison, corpus, packed and optional reader checks.
- Run the unit tests on another Node version with its bin directory first on PATH. Node 22.13.0 uses `node --test --experimental-test-isolation=none test/*.test.mjs`. Later versions use `--test-isolation=none`.
- `sh test/compare-all.sh "$reference"` runs the comparison scripts one after another. They are independent, so several can run in parallel if each has its own `TMPDIR`.
- `compare-reader-model.mjs` and `compare-reader-model-inputs.mjs` fail about once in eight runs with `ENOENT` for `/tmp/tmp-*`. ExcelJS's own streaming reader removes a temporary file that it still reads. Run the script again. `compare-unstyled-cells.mjs`, `compare-empty-formats.mjs` and `compare-extended-errors.mjs` can fail inside the same reader with `Cannot read properties of undefined (reading 'sheets')`. It also misses hyperlink parts, mostly on a busy machine, so `compare-hyperlink-reader.mjs` repeats its reads, but never those of ExcelTS. `compare-reader-order.mjs` rarely loses a deferred sheet, twice in 230 runs under load and both times in ExcelJS. Its message names the library. A miss in ExcelTS is a defect. `compare-reader-examples.mjs` can miss the last sheet for the same reason: under load, ExcelJS lost it in 8 of 1,672 reads and ExcelTS in none of 2,538. `compare-partial-colors.mjs` can get a row without its styles from it: 2 of 2,284 reads in ExcelJS, none of 2,284 in ExcelTS. The specs of ExcelJS have a limit of five seconds each, and the one for `huge.xlsx` needs two seconds of processor time, so run them when the machine is not busy. `compare-shared-styles.mjs` loses the style for the same reason: ExcelJS in 31 of 9,322 reads, ExcelTS in none of 9,322. `compare-clock-serials.mjs` can fail with the `sheets` message.
- Remove `lib` and `dist` before a build that follows deleted or renamed sources. Otherwise `npm run check:package` reports obsolete files.

## Not verified

- Desktop Excel. The unlisted error codes, a list rule without a formula, overlapping array formulas, the sheet name `history` in lower case, names such as `A1` and a workbook whose sheets are all hidden follow ExcelJS or the file format without a check in Excel.
- Most of M5 in Excel. The owner opened the two workbooks of `test/excel-sample.mjs` in Excel for Windows on 2026-12-26 without a repair message. The ribbon is that of Microsoft 365. Screenshots show the headers, sorted rows, both pictures, note, table, charts, shapes and pivot totals as intended. Nobody reported on the look of the header picture. They cover grouped headers, table column widths, a sorted range, a rotated picture, a picture in a cell and in a header, a note, a column and a pie chart, two shapes, a pivot table and a password. Kept charts, shapes and pivot tables of loaded files, moved references, protection, `ignoredErrors`, the other chart types and shapes, and streamed files with these features are still unchecked there.
- Firefox, Safari and macOS. On Windows only `test/installed.mjs` ran, on Node 26.4.0 on 2026-12-30. The unit tests did not.
- The original files of the first migration trial. The owner supplied measurements and profiles. Only the synthetic workload ran locally.

## Remaining risks

- An 850 kB hostile file can take 35 seconds and 1.9 GB in the document reader before it is rejected. A file near several limits at once can exhaust a 2 GB heap. [READER](READER.md#default-budgets) tells callers to lower the limits for untrusted files.
- A producer that never yields to Node sends nothing until it does, and spills to disk meanwhile.
- Saving has no limits. A small hostile file can take long to save again.

## Previous plans

See the [handoff at v0.1.2](https://github.com/TheGU/excelts/blob/v0.1.2/docs/HANDOFF.md#previous-plans) for the first publication, Jest compatibility, the earlier import experiments and the implementation and review history. The [changelog](../CHANGELOG.md) tracks released behavior.

## Next action

For the [1.0 review](ROADMAP.md#toward-10), repeat the same-file import benchmark on the original exports with application adapters enabled. Compare result hashes, elapsed time and peak memory under the deployment limits.
