# Session handoff

Updated 2026-12-31. M0 through M3 and the features of [M5](ROADMAP.md#m5--features-beyond-exceljs) are complete. So is the code of [M4](ROADMAP.md#m4--scale-and-broader-compatibility). Two independent reviews of the features are done and their findings are fixed. What remains needs the owner. Read [AGENTS.md](../AGENTS.md). Keep routine checks local and Actions manual. Only the owner publishes.

## Objective and state

Mirror the public features and declarations of ExcelJS 4.4.0. The [feature inventory](FEATURES.md) separates what neither library covers from deliberate differences. The guide lists the [differences](GUIDE.md#differences-from-exceljs-440). Follow the [acceptance policy](ARCHITECTURE.md#acceptance-policy) when a new input fails.

Work on 2026-12-25 started from a measurement. ExcelJS opened 1,082 of 1,084 sample workbooks, most of them saved by Excel, and ExcelTS opened 337. ExcelTS now opens the same 1,082 and saves them again without losing content that ExcelJS keeps. An audit of every open item in the feature inventory and three independent reviews followed. Their confirmed findings are fixed or documented:

- Reading skips unsupported records in the way ExcelJS does. Resource limits, archive checks, XML checks and cancellation did not change.
- Edits through merges, shared formulas and table rows resize them instead of failing.
- Loose JavaScript settings work where ExcelJS writes a valid file from them.
- Formulas keep their expression beside a hyperlink.
- Setting validation rules or merges in a loop no longer scans the whole sheet each time. The [loop benchmark](BENCHMARKS.md#rules-and-merges-set-in-a-loop) checks this.

## Last verified checkpoint

All checks ran on commit `943f1fa`, version 0.1.0, on Linux x64, Node 22.13.0, 24.22.3 and 26.15.0, npm 10.9.9, TypeScript 7.0.2. The commit after `ffa64a0` changes the package name and no file in `lib`, `dist` or `src`. For it ran again: `npm run verify:local`, the packed check, the comparisons on Node 22.13.0, the ExcelJS specs, the declarations and the other readers. Version 0.1.1 adds `dist/excelts.cjs` and changes the entry points. All other files in `lib`, `dist` and `src` are those of 0.1.0, so the rows below stay valid. For it `npm run verify:local` with 2,358 unit tests, the packed check and the Jest runs passed.

| Check                           | Result                                                                                                                                                                                                                                                                                                                                                                          |
| ------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Unit tests                      | 2,354 passed on each of the three Node versions, none skipped                                                                                                                                                                                                                                                                                                                   |
| Comparison with ExcelJS 4.4.0   | 317 scripts, 349 runs per Node version. One failed on Node 22.13.0 and passed five times when repeated. The streaming reader of ExcelJS lost the styles, as it did in 30 of 9,138 reads under load, against none with ExcelTS                                                                                                                                                   |
| ExcelJS specs                   | 193 integration, one end-to-end and 136 document unit tests ran. The 23 listed differences failed as expected and nothing else did                                                                                                                                                                                                                                              |
| Corpus                          | 1,084 files. Both libraries opened 1,082. No failed save, reload or stream                                                                                                                                                                                                                                                                                                      |
| Re-save readback                | 1,081 copies compared through openpyxl 3.1.5 without unexpected loss. openpyxl cannot read three originals                                                                                                                                                                                                                                                                      |
| Charts, shapes and pivot tables | 448 charts, 2,594 shapes and 25 pivot tables of the corpus are the same XML after a save. 24 charts of Excel built again with `addChart` have no unlisted difference                                                                                                                                                                                                            |
| Moved references                | LibreOffice made the same random edits in 150 workbooks and agreed in 11,356 places. This ran on `f0642fd`                                                                                                                                                                                                                                                                      |
| `npm run verify:local`          | Passed on Node 24.22.3                                                                                                                                                                                                                                                                                                                                                          |
| Packed consumers                | Node 22.13.0, 24.22.3 and 26.15.0 and five browser bundles in Chromium 159                                                                                                                                                                                                                                                                                                      |
| Declarations                    | The consumer fixtures compile with TypeScript 5.9.3 against both libraries                                                                                                                                                                                                                                                                                                      |
| Other readers                   | XlsxWriter input, image readback, LibreOffice 24.2.7.2 table and grid recalculation, Bluebird                                                                                                                                                                                                                                                                                   |
| Stress and memory               | Both stress scripts and all benchmark scripts passed on the three versions                                                                                                                                                                                                                                                                                                      |
| Speed                           | CPU time on Node 22.24.0 for 15,000 rows of six mixed values with a font, a fill and a number format in each row. Against `3f0985b`, the state before the features, the median of three runs is 4% lower for writing, 2% higher for styling, 6% higher for reading and 7 ms or 10% higher for building. Single runs of the same code differ by up to 25%. Measured on `f0642fd` |
| Package 0.1.0                   | Published. SHA-1 `6642526eb774cdadb738812aaf85b7ad37cdb852`. In an empty project it runs `test/installed.mjs` on the three Node versions on Linux and on Node 26.4.0 on Windows                                                                                                                                                                                                 |
| Package 0.1.1                   | `thegu-excelts-0.1.1.tgz`, 980 files, 2,821,109 bytes, SHA-256 `3d30d8617a602f3a1de1373e6885e393a24c0b55082bfef612c9aaa18b93b500`                                                                                                                                                                                                                                               |
| Jest                            | `test/jest.mjs` passed with Jest 28.1.3, 29.7.0 and 30.5.2 on each of the three Node versions. With 0.1.0 it fails                                                                                                                                                                                                                                                              |
| Bundlers                        | webpack 5.114.5 and esbuild pick `lib` for `require`, for Node and for browsers. The browser bundle of webpack is the same as with 0.1.0. Vitest 5.1.2 passed                                                                                                                                                                                                                   |
| `npm audit`                     | No known vulnerability on 2026-12-26                                                                                                                                                                                                                                                                                                                                            |

## Reproduce

- `npm run check` for routine changes. `npm run verify:local` with openpyxl 3.1.5 on `python3` for XLSX changes. See [local verification](../CONTRIBUTING.md#local-verification) for the comparison, corpus, packed and optional reader checks.
- Run the unit tests on another Node version with its bin directory first on PATH. Node 22.13.0 uses `node --test --experimental-test-isolation=none test/*.test.mjs`. Later versions use `--test-isolation=none`.
- `sh test/compare-all.sh "$reference"` runs the comparison scripts one after another. They are independent, so several can run in parallel if each has its own `TMPDIR`.
- `compare-reader-model.mjs` and `compare-reader-model-inputs.mjs` fail about once in eight runs with `ENOENT` for `/tmp/tmp-*`. ExcelJS's own streaming reader removes a temporary file that it still reads. Run the script again. `compare-unstyled-cells.mjs`, `compare-empty-formats.mjs` and `compare-extended-errors.mjs` can fail inside the same reader with `Cannot read properties of undefined (reading 'sheets')`. It also misses hyperlink parts, mostly on a busy machine, so `compare-hyperlink-reader.mjs` repeats its reads, but never those of ExcelTS. `compare-reader-order.mjs` rarely loses a deferred sheet, twice in 230 runs under load and both times in ExcelJS. Its message names the library. A miss in ExcelTS is a defect. `compare-reader-examples.mjs` can miss the last sheet for the same reason: under load, ExcelJS lost it in 8 of 1,672 reads and ExcelTS in none of 2,538. `compare-partial-colors.mjs` can get a row without its styles from it: 2 of 2,284 reads in ExcelJS, none of 2,284 in ExcelTS. The specs of ExcelJS have a limit of five seconds each, and the one for `huge.xlsx` needs two seconds of processor time, so run them when the machine is not busy. `compare-shared-styles.mjs` loses the style for the same reason: ExcelJS in 31 of 9,322 reads, ExcelTS in none of 9,322. `compare-clock-serials.mjs` can fail with the `sheets` message.
- Chromium refuses its sandbox when it runs as root. Point `EXCELTS_CHROMIUM` at a wrapper outside the repository that adds `--no-sandbox`.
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
- The reader uses sax 2.0.1. A newer zip.js 2.31.1 is available. `npm audit` reports no known vulnerability in the locked versions.

## Active plan

### Reader release 0.1.2 · 2026-12-31

The owner requested sax 2.0.1, the measured cell optimizations, full checks and
publication on GitHub and npm. The lead updated the XML decoder, row and value
handling and the three most frequent budget counters. The new long-attribute
test reproduced a buffer failure and now passes. The markup test requires
an XML error for undeclared prototype names and verifies explicitly bound
prefixes. All 4,000 generated XML examples matched the previous decoder.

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
- `npm audit` reported no known vulnerabilities. The publish dry run passed.
  SHA-256 of `thegu-excelts-0.1.2.tgz` is
  `19836be18c0d726ac21c7ebe55b3931514e15ee348d992cf077a5700adf96e28`.

The corpus at ExcelJS v4.4.0 and XlsxWriter `ce14035` had 1,112 eligible files.
Each library opened 1,110. The only file ExcelJS opened and ExcelTS rejected
was the expected `missing-bits.xlsx`. There were no unexpected streaming,
save or reload failures. A separate stream of the excluded `huge.xlsx` yielded
150,002 nonempty rows in both libraries.

The [installed package comparison](BENCHMARKS.md#mixed-worksheet-imports)
verified every value in all 18 runs. The median XLSX time fell from 21.196 s
to 8.392 s. ExcelJS took 9.232 s. The original application is still unmeasured.
npm web login returned HTTP 403 while checking the login status.

## Previous plans

### Large worksheet imports · 2026-12-31

The first migration trial reported 13.85 s against 4.61 s on the same file.
Bypassing the application's adapters left 13.52 s. The owner requested a local
optimization with sax and the existing safeguards. See the [design](ARCHITECTURE.md#xlsx-input--2026-12-14)
and the [benchmark and reproduction steps](BENCHMARKS.md#mixed-worksheet-imports).
The original workbooks and application are unavailable here.

The lead changed `src/xlsx/reader/xml.ts` to recognize a bounded subset of cells at
row boundaries established by sax. The existing row and cell decoders stay in use.
`test/worksheet-cells.test.mjs` failed on redundant SAX work before the change.
Its other checks cover byte splits, namespaces, malformed input, budget boundaries
and atomic document loads. A local comparison on 4,000 varied inputs also matched
the old decoder's events and errors.

- Baseline `043dde3`, Node 24.22.3, npm 11.19.1. `npm ci --ignore-scripts` and
  `npm run check` passed, 2,358 tests. The synthetic XLSX read fell from 26.143 s
  to 9.870 s. Every import checked all 1.95 million cells.
- 34 comparisons passed with an isolated ExcelJS 4.4.0 installation. Run
  `node test/compare-<name>.mjs "$reference"` with an absolute prefix for
  `worksheet-*`, `reader-*`, `stream-reader`, `ignore-nodes`, `exceljs-output`,
  `hyperlink-reader`, `stream-styles` and `shared-styles`.
- `sh test/packed.sh` passed with Node 24.22.3 and 26.15.1 and five browser
  bundles in a VM. The installed package matched `src`, `lib` and `dist` byte
  for byte. Node 26.15.1 passed 32 focused reader tests.
- `npm run verify:local` passed on Node 24.22.3 with 2,363 tests, no skips,
  the type and package checks, and openpyxl 3.1.5 readbacks.

The same workbook on Node 26.15.1 took a median of 25.061 s on the baseline
and 8.841 s with the installed local package. The local checks are complete.
The original application still needs a repeat. No version change or publication.

### First release on npm

The owner checked the sample workbooks in Excel for Windows on 2026-12-26, sent screenshots and asked to make the repository ready for npm and for a guide to publish it. The owner publishes. Nobody else runs `npm publish`.

1. Windows, because the owner uses it and nothing ran there yet. This session may not change workflow files, so a hosted Windows run needs the owner. Review the file and spool code for Windows, keep LF line endings with `.gitattributes`, and give the owner a short check to run with the archive before publishing.
2. `package.json`: version 0.1.0, no private flag, links, keywords, and `main` and `types` for older TypeScript settings. Check with publint, `attw` and a consumer with TypeScript 5.9.3 and `moduleResolution: node10`.
3. A short README, because npm cuts it off after 64 kB and it had 150. The manual moves to `docs/GUIDE.md` and the verification to `CONTRIBUTING.md`. `test/readme.test.mjs` runs the examples. New `CHANGELOG.md` and `SECURITY.md`. The release steps replace the prerelease list in RELEASE-READINESS.
4. Found with the new `test/installed.mjs`: opening or saving a file with a password took four seconds, because each of 100,000 hash rounds was a call of Web Crypto. Node now computes them itself in 0.15 seconds, also for `sheet.protect`.
5. Full checks, then a tested archive for the owner, who publishes that file.

6. On 2026-12-30 the owner ran `test/installed.mjs` with the archive on Windows, x64, Node 26.4.0: everything passed. npm then refused the name `excelts` as too similar to `exceljs` and proposed `@thegu/excelts`. Nothing was published. Rename the package to `@thegu/excelts` with `publishConfig.access: public`, because npm keeps scoped packages private otherwise. Files: `package.json`, the lockfile, every import of the package by name in tests, benchmarks, the example and the documentation. The names of the scripts (`dist/excelts.js`), the global `ExcelTS`, the temporary folders and the repository stay. Check: no import of `excelts` is left, `npm run check`, the comparisons, the packed check, and `npm publish --dry-run` with public access.

All steps are done. The owner published `@thegu/excelts` 0.1.0 on 2026-12-30, built from commit `0af8da3`. npm released it six minutes after the upload and serves the tested file. Installed from npm, it passes `test/installed.mjs` on the three Node versions on Linux, and the first README example runs as ESM, CommonJS and TypeScript 5.9.3. The owner ran the same check with the package from npm on Windows x64 with Node 26.4.0 and created the [GitHub release](https://github.com/TheGU/excelts/releases/tag/v0.1.0). A build of the tag `v0.1.0` gives the published archive byte for byte.

Acceptance: a project outside the repository installs the archive and runs the first README example in ESM, CommonJS and TypeScript.

### Version 0.1.1: Jest (done)

The owner asked on 2026-12-30 to make the package load in Jest without settings. Jest reads the `require` entry of a package and cannot load an ES module there.

1. `scripts/browser.mjs` also writes `dist/excelts.cjs`: the Node build of `lib/index.js` as CommonJS, with the dependencies and their licenses inside, because the entry of zip.js that ExcelTS uses exists only as an ES module.
2. `package.json`: the entry `.` and both `dist/es5` paths get the conditions `types`, `module-sync` (Node), `module` (bundlers), `require` with `node` and `default` (Jest with the environments node and jsdom) and `default`. Node keeps one implementation for `import` and `require`.
3. Tests: `test/commonjs.test.mjs` loads the file in a separate context, as Jest does, and compares the exports and a round trip through files, passwords and streams. It also checks which file each condition selects. `test/jest.mjs <folder>` runs real Jest from a folder outside the project.
4. Version 0.1.1, changelog, README, architecture note. Then the release steps.

Found: `jsdom` has no `TransformStream`, which zip.js needs while it loads, no `TextEncoder` and no `structuredClone`. ExcelTS cannot load there without help. ExcelJS 4.4.0 does not load there either in Jest 28 and 29. The guide has a small environment that takes these from Node, and `test/jest.mjs` runs it.

Acceptance: Jest 28, 29 and 30 pass on Node 22.13.0, 24.22.3 and 26.15.0, with JavaScript and ts-jest without settings, and with the `jsdom` environment of the guide. In Node, `require` and `import` return the same classes. webpack, esbuild and Vitest still pick `lib`. All existing checks pass.

### Feature stage

The owner approved the differences from ExcelJS and the start of the features on 2026-12-26, and named issues 36 to 38 as often needed. The default behavior stays that of ExcelJS, so an existing program writes the same file as before. Every feature needs a failing test first, a check with an independent reader, declarations, and a README section. Nothing can be opened in Excel here, so say so where it matters. One owner and one local branch each:

All issues from 22 to 38 are merged and closed. No task is active.

Two independent reviews of the merged result ran on 2026-12-26: combinations of the features in the document model, and damaged or hostile input to the new readers and streams. Beside them, two more errors turned up. A pivot source whose header is covered by a merged cell now fails the save with a clear error. A loaded sheet without `pageSetup` was saved with one that had no paper size, which means Letter. Like ExcelJS, ExcelTS now writes none.

Findings of the reviews, all reproduced and fixed with tests that failed before:

- A new text in a header with a loaded picture made the save throw. A picture without `&G` is now left out.
- A cell or header with a loaded picture, copied to another workbook, threw or showed another picture of that workbook.
- A chart name or title below grouped headers was empty when its header was merged down.
- A long number in a header picture and many axes in a chart blocked the reader for minutes, beyond its time limit.
- An object with a corner number of 22 digits was saved with a number in another form.
- The streaming reader waited forever for a Blob that does not answer.
- A chart frame without a reference to its chart was saved without the chart. The frame is now dropped too.
- A column with an empty `children` list threw. ExcelJS ignores the field.

Not changed: a damaged chart, shape or pivot table is kept as it was. See the tradeoffs in the architecture notes.

Merged, each with `npm run verify:local`, the 23 listed ExcelJS spec differences and nothing else, and all 349 comparison runs on Node 24.22.3:

- 36 and 37 in `src/core/column-groups.ts`, `column.ts` and `table.ts`. 1,996 unit tests.
- 29, 35 and 24 in `src/core/protection.ts`, `ignored-errors.ts` and `src/xlsx/styles.ts`. Rows moved by an edit leave the ranges of `ignoredErrors` in place. 2,019 unit tests. One comparison failed inside the reader of ExcelJS, see above.
- 32 and 31 in `src/core/image.ts`, `anchor.ts`, `src/xlsx/drawing.ts` and `note-size.ts`. The anchor of a rotated picture stays as in the file: the box after the nearest quarter turn. LibreOffice drew the pictures and note boxes in the expected cells. Excel is unchecked. 2,039 unit tests. One comparison failed inside the reader of ExcelJS.
- 38 in `src/core/row-sort.ts`. Whole formats move, while Excel leaves borders in place. References with a sheet name do not shift, as in Excel. LibreOffice recalculated 300 formulas after a sort with matching results. Sorting 100,000 rows takes two to four times as long as writing them. 2,070 unit tests. Two comparisons failed inside the reader of ExcelJS.
- 33 in `src/core/header-pictures.ts` and `src/xlsx/header-pictures.ts`. The pictures of 21 files written by Excel load and save with the same sections, sizes and image bytes. LibreOffice shows no header picture, not even of a file from Excel, so nobody has looked at a rendered one. 2,080 unit tests. Two comparisons failed inside the reader of ExcelJS and passed when repeated.
- 30 in `src/core/password.ts` and `src/xlsx/crypto/`. msoffcrypto-tool decrypts the files with a passing integrity check, and openpyxl and LibreOffice open them. LibreOffice and msoffcrypto-tool files load. The AES-192 file of msoffcrypto-tool fails in msoffcrypto-tool itself, which does not shorten the key to 24 bytes. A decryption written from the specification confirms the result of ExcelTS. Excel is unchecked.
- 34 in `src/core/value.ts`, `src/xlsx/cell-images.ts` and `src/xlsx/reader/cell-images.ts`. The 26 picture cells of 14 files written by Excel load and save with the same images, texts and links. LibreOffice shows `#VALUE!`, also for the file of Excel. Checked together with 30: 2,107 unit tests. One comparison failed inside the reader of ExcelJS and passed when repeated.
- 22 in `src/core/preserved.ts`, `src/xlsx/reader/capture.ts`, `kept-parts.ts`, `kept-drawings.ts` and `src/xlsx/kept-writer.ts`. In 1,084 sample files, 448 charts, 2,594 shapes and 25 pivot tables keep their canonical XML, relationships and content types, and openpyxl reads the same charts and pivot tables. LibreOffice drew 23 of the files the same before and after. The samples have no SmartArt, connectors or newer chart types, so only written test files cover these. A chart sheet is still lost. Copying a pivot table to another sheet repeats its cache, and a connector that ends at a plain picture loses that end. Excel is unchecked. 2,146 unit tests, all 349 comparison runs, and the corpus checks passed: 1,082 files open and save, 1,081 copies compared, no unexpected loss.
- 28 in `src/platform/` (`browser-spool.ts`, `browser-events.ts`, `browser-input.ts`, `blob-input.ts`, `web-output.ts`, `web-source.ts`). Chromium wrote and read one million rows of six cells with 8 MB of live heap. The Node output keeps its bytes. The review fixed two errors: in Node, an aborted read never cancelled a stalled web stream, and a chunk without bytes ended the input as if it were complete. Firefox, Safari, web workers and `showSaveFilePicker` are untested. 2,187 unit tests. Two comparisons failed inside the reader of ExcelJS and passed when repeated.
- A fix for 22: the declarations of the package named types of `sax`, which consumers do not have, so TypeScript without `skipLibCheck` reported an error. `npm run check:package` now finds this. Run `test/packed.sh` before each merge that adds declarations.
- 27 in `src/core/pivot-table.ts` and `src/xlsx/pivot-table.ts`. The parsed definition and cache equal those of 22 pivot tables that Excel wrote. The 23rd has no field, which `addPivotTable` refuses. LibreOffice calculates the tables, and its sums, counts and averages match a script. With three values of one field it shows a wrong column, also for the file of Excel. The two switches for totals have swapped names in the file. The files of Excel do not prove which is which, but LibreOffice and XlsxWriter agree. An option to keep the column widths (ExcelJS 2997) is not there, because its effect cannot be checked without Excel. 2,197 unit tests, all 349 comparison runs and the packed consumers passed.
- 23 in `src/core/chart.ts`, `chart-options.ts`, `position.ts`, `src/xlsx/chart.ts`, `chart-data.ts` and `src/xlsx/reader/chart-summary.ts`. `test/chart-files.mjs` builds 24 charts of Excel again and gets the same XML, apart from the differences listed there. 1,183 stored series equal those of Excel. LibreOffice shows all seven types. Stored values of hidden cells and booleans could not be compared, because no file of Excel at hand has them. 2,229 unit tests, all 349 comparison runs and the packed consumers passed.
- 26 in `src/core/shape.ts`, `shape-options.ts`, `drawn-object.ts`, `settings.ts`, `src/xlsx/shape.ts` and `src/xlsx/reader/shapes.ts`. Ten text boxes of Excel, built again, give the same XML apart from the shape ID and `editAs`. No file of Excel at hand has another new shape. Its default look is the one that EPPlus writes. LibreOffice shows all 187 types. 2,239 unit tests and the packed consumers passed, and 349 comparison runs, two of them when repeated.
- 25 in `src/core/references.ts`, `reference-moves.ts`, `rule-moves.ts`, `drawing-moves.ts` and `kept-moves.ts`. A random test compares every edit with a model that follows each cell. `test/reference-moves.mjs` repeats random edits in LibreOffice: 150 workbooks agreed in 11,356 places, apart from two differences named in the README. How rules split follows the file format and was compared with no application. 2,341 unit tests and the packed consumers passed, and 349 comparison runs, one of them when repeated.
- On a busy machine the streaming reader of ExcelJS sometimes loses the styles or throws `reading 'sheets'`: 14 of 3,200 reads of one file, against none with ExcelTS. A comparison script that fails like this passes when you run it again alone.

Design of 22: kept content is parsed with the bounded XML reader and written again in canonical form, never copied as raw text. The result is text with slots for what the writer has to fill in: anchor corners, relationship ids of a drawing, differential styles, number formats and the pivot cache id. Parts form a graph below the sheet. Paths are assigned at save. Only a fixed list of relationship types is followed, without macros, controls, OLE objects, slicers and connections. If anything that an object needs cannot be kept, the whole object is dropped as before, because a dangling reference makes Excel repair the file. Strict files keep nothing. Later features build on the same slots.

Decision for 25: ExcelJS programs often correct formulas themselves after an insert. Moving them automatically would shift them twice without a warning. So the new behavior needs a setting on the workbook and is off by default.

Design of 25:

- `workbook.adjustReferences`, `false` by default, on the document `Workbook` only. Models and files do not carry it. A streaming writer has committed sheets that cannot change, so it has no such setting.
- It covers `spliceRows`, `insertRow`, `insertRows`, `spliceColumns` and an inserting `duplicateRow`. The net edit decides: `spliceRows(5, 2, a, b, c)` replaces rows 5 and 6 in place and inserts one row, so references to rows 5 and 6 stay. Inserted values are taken as given.
- A deleted cell reference becomes `#REF!`. Ranges grow, shrink and move as in Excel. External books, 3D spans, structured references and links to a place in the workbook do not change.
- Formulas move in every sheet, in rules, tables, names and kept charts. In the edited sheet, the ranges of rules, filter, print area and titles, row breaks, `ignoredErrors`, pictures and explicit note rectangles move too. A shared formula group splits where one text no longer fits all cells. A conditional format or validation with relative references splits the same way, because each cell keeps its own references. Excel makes several rules of it too. Rules that depend on the whole range, such as color scales, stay one record.
- `translateFormula` and the new code share one walk over the formula text. Everything is planned before the first change, so an edit that throws changes nothing.
- Checks: LibreOffice performs the same edit and its formulas are compared, plus a seeded random test against a model that tracks each cell.

Design of 23, 26 and 27, on top of 22. A new chart, shape or pivot table is plain data in the model and becomes a kept part at save, so the package code has one path. `sheet.addChart(options, position)`, `addShape(options, position)` and `addPivotTable(options)`, each with a `get...s` that also lists loaded ones and a `remove...`. To change one, remove it and add another. A loaded one that nobody touches keeps its markup. Unknown options throw.

- Charts: column, bar, line, area, pie, doughnut and scatter. References are text for one row or column, on the sheet of the chart unless they name another. The caches are made at save from the cells, and dates and texts must be right because other programs show them. The streaming writer writes references without caches, as XlsxWriter does with flushed rows. The writer always states what readers guess differently, such as `c:delete` of an axis and `c:autoTitleDeleted`. Combined charts, second axes, trend lines and error bars come later if somebody needs them.
- Shapes: the preset forms with text, fill, line, font, rotation and alternative text. A text box is a rectangle with a flag.
- Pivot tables: fields by name, eleven functions, three layouts, source by range or table. The file has the definition with refresh on load and no calculated cells. Excel fills it when it opens the file, and LibreOffice 24.2 does so with files of XlsxWriter. In Excel's protected view the area stays empty until editing is enabled.
- References of new charts and pivot sources move with `adjustReferences` of 25.

Design of 28: first `xlsx.write` and `csv.write` accept a `WritableStream`. The streaming reader takes a `Blob` for random access and gathers other input into one. The streaming writer compresses with a stream in the browser and keeps waiting rows in `Blob`s where Node uses a file. Node code stays out of the browser bundles.

### Finished: limits, bugs and gaps against ExcelJS

The owner asked on 2026-12-25 to raise the default limits, questioned whether streaming works like ExcelJS, and asked to fix bugs and missing features that ExcelJS still has open.

1. **Limits.** Merged. See [the defaults](READER.md#default-budgets). The clock stands still while a caller holds a row. An index by row replaced the scans that made merges, validation rules and name ranges slow in large sheets.
2. **Live output.** Merged. The ZIP is sent while rows are committed, at the same points as in ExcelJS. See [STREAMING](STREAMING.md).
3. **ExcelJS backlog.** The triage of all 840 open issues and pull requests is complete. See [the results](EXCELJS-ISSUES.md). The owner decided on 2026-12-25 to fix clear bugs now and to start new features only when ExcelTS matches ExcelJS. Issues 1 to 21 in this repository are the bugs, 22 to 35 the features. Work packages, one owner and branch each, a failing test first:
   - Cell style isolation: issue 1 is merged. A setter on a cell that shares its format costs about 0.4 to 0.6 times more than before, because the cell now gets its own style.
   - Pictures and note ids: issues 3, 12 and 21 are merged. XlsxWriter writes the same corners and note ids. `wip/picture-features` keeps an untested draft of issue 32 (rotation, alternative text, removal).
   - Links, sheet names, names on whole rows and columns, text ahead of runs and CSV numbers: issues 10, 11, 13, 14, 17 and 18 are merged. ExcelJS 4.4.0 cannot read internal links written the way Excel writes them. This cost is accepted.
   - Tables without rows, function prefixes with `LET` and `LAMBDA` parameters, and dynamic arrays: issues 4, 6 and 7 are merged. Not checked in Excel, which matters most for `insertRow`.
   - Input gaps are merged: Strict Open XML files (2695), a column with a header and no width beside `defaultColWidth` (1884), a rule with `priority: 0` (1529), `protect()` without arguments (2664).
   - Validations and conditional rules: issues 5, 8, 15, 16 and 20 are merged. Not checked in Excel, and no extension block written by Excel was at hand. Assigning a link with a loaded tip over 255 characters to a cell throws, also through `row.values = other.values`.
   - Default font, named styles, palette, quote prefix and East Asian dates: issues 2, 9 and 19 are merged. Formatting on the first cell format of a file is still dropped for cells without a format. A streaming writer writes only the style Normal.
   - Load time of large styled files before the [scalar cell shortcut](BENCHMARKS.md#mixed-worksheet-imports): one million styled cells take 7.9 s of CPU time against 4.4 s in ExcelJS. Half of it is the `sax` parser. Parsing this sheet alone takes 3.2 s with `sax` and namespaces, 2.0 s with `sax` without namespaces and 1.7 s with `saxes`, the parser of ExcelJS, whose last release is from 2021. On 2026-12-31 the owner chose to keep sax and the existing safeguards.
4. **Source review.** The owner asked on 2026-12-25 to confirm behavior from the ExcelJS 4.4.0 source instead of inferring it. The source is MIT licensed. Read it to settle how a feature works and why, then implement from the ExcelTS model and test both libraries. Do not copy code. If a substantial part is ever copied, add the ExcelJS copyright and license notice to the repository and the package. All of `lib` is reviewed. The lead reproduced the main findings. Each becomes a fix that matches ExcelJS:
   - Loose model inputs, custom fields on cells, rows, columns and worksheets, and assignable sheet properties: merged.
   - File reading is merged: rows and cells in any order, repeated rows, late or repeated `cols` and `sheetData`, inline text beside a formula or in `v`, merge records that are no range, a leading slash in entry names, an empty `core.xml`, sizes outside the limits of Excel, archives whose directory lacks the data descriptor flag of their entries (fflate `Zip` writes them), `Blob`, binary string, number array and promise as input, ISO text as a date limit, font `shadow`, `condense` and `extend`, `border.color`. Coordinates outside the grid stay an error, because the saved file would need a repair.
   - `cell.font`, `cell.fill` and `cell.border` of a formatted cell report the first record of the file: merged.
   - CSV: merged.
   - Stream life cycle is merged: a worksheet reader kept after the loop, a `break` or the next sheet can still be read, as in ExcelJS. Also empty sheet names, loose writer options, `null` options, the value of `commit()` and messages for missing files. A program that skips sheets keeps its temporary file until collection, the time limit, an abort or exit.

5. **Independent review of the merged result, 2026-12-26.** Two reviewers read all source changes since `86e6c08` and reproduced each finding. Fix with a failing test first:
   - Validations copied from a cell of a range, table edits beside long link tips, parameters of `LET` and `LAMBDA`, overlapping tables through the `tables` setter, `_xlnm._FilterDatabase` in a model from ExcelJS, the format of icon sets in the extension block, the default column width beside a format, and `fillFormula` over a part of a shared group: merged. A fill over a master without a `ref` still makes the save throw if followers lie outside the range.
   - Copies of validation rules needed three attempts: merged. The origin of a copied rule must never be stored on the caller's object, because a read would then change what the rule means elsewhere. See the validation regions in the [architecture notes](ARCHITECTURE.md). A random test in `test/validation.test.mjs` compares what every cell checks after copies, reads, model transfers and reloads. Left as they are: a spread copy of a rule that was frozen after a read does not move, and methods of a class instance with private fields throw on a rule that was read.
   - CSV files with too many records, closed and aborted responses, load time of many tall links, rules, merges and repeated names, attributes over 64 KiB, null options, conditional formats with very many areas and `xlsx.load` on a streaming writer: merged.
   - Known and left: `gte="0"` of icon set thresholds is dropped, as in ExcelJS. `unMergeCells` over many merges is quadratic, but faster than before.

First step of each item: reproduce the behavior in a small script against ExcelJS 4.4.0.

## Next action

Finish the [release steps](RELEASE-READINESS.md#release-steps) for 0.1.2.
Repeat the same-file migration benchmark on both exports in the original
application with its adapters enabled. Compare result hashes, elapsed time and
peak memory. The original workbooks are unavailable here.
