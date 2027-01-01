# Contributing

Thank you for helping. Report an error with the smallest program or workbook that shows it, and remove private data first. For a larger change, open an issue before you write code.

ExcelTS aims to do what ExcelJS 4.4.0 does wherever that gives a file that Excel opens. The [acceptance policy](docs/ARCHITECTURE.md#acceptance-policy) decides the other cases.

## Set up

Use Node.js 22.13 or later. In a checkout run:

```sh
npm ci --ignore-scripts
npm run check
```

`npm run format` corrects the formatting. Examples in the checkout can import `@thegu/excelts` by its name.

A change needs a test that fails without it. Describe a new option or a difference from ExcelJS in the [guide](docs/GUIDE.md), and add a line to the [changelog](CHANGELOG.md).

Maintainers and coding agents start with [AGENTS.md](AGENTS.md), the [current handoff](docs/HANDOFF.md), the [roadmap](docs/ROADMAP.md) and the [architecture decisions](docs/ARCHITECTURE.md). [Release readiness](docs/RELEASE-READINESS.md#release-steps) has the steps of a release.

When the checks pass, open a pull request against `main` or merge the verified change into `main` if you have approval. Confirm the commit reached the intended branch. Tag releases from the verified commit on `main`.

## Local verification

Run `npm run check` for routine changes. It checks formatting, builds JavaScript and declarations, runs the Node tests and type-checks a consumer. With dependencies installed it works offline. A clean checkout can also use `npm ci --offline --ignore-scripts` if the npm cache already contains the locked packages.

For XLSX changes, set up the reference readers once outside the repository. These setup commands use the network. The ExcelJS installation is optional and isolated from the package dependencies.

```sh
reference="$HOME/.cache/excelts-reference"
python3 -m venv "$reference/reader"
"$reference/reader/bin/python" -m pip install openpyxl==3.1.5 et-xmlfile==2.0.0
npm install --prefix "$reference" --ignore-scripts --no-audit --no-fund exceljs@4.4.0
```

Run the checks offline from the repository root in a POSIX shell. The first check includes `npm run check` and the openpyxl readback. The second runs every ExcelJS runtime comparison, repeats date-sensitive examples in three time zones and verifies the runtime and workflow inventories. It stops on the first error. To repeat one comparison, run its printed filename with Node and the reference prefix, for example `node test/compare-image-examples.mjs "$reference"`.

```sh
reference="$HOME/.cache/excelts-reference"
. "$reference/reader/bin/activate"
npm run verify:local
sh test/compare-all.sh "$reference"
```

`npm run check:package` verifies that the offline npm dry run contains exactly the expected sources, JavaScript, declarations, source maps, all four browser script files with license notices and package metadata. It runs in `verify:local`. If obsolete compiler output is detected, move the previous `dist` and `lib` directories aside and rebuild. The compiler now writes the ESM library to `lib`. Browser assets stay in `dist`.

To [check TypeScript migrations](docs/COMPATIBILITY.md#typescript-migration-fixtures), install TypeScript 5.9.3 in the isolated reference prefix and run `node test/consumer-compatibility.mjs "$reference"`. Pass a second prefix if the compiler is installed separately. With Bluebird available in the isolated prefix, run `node test/promise-provider.mjs "$reference"` to check the optional Promise integration.

To check the newer features in desktop Excel, run `node test/excel-sample.mjs <folder>` and open the two workbooks. The script says what to look for.

To repeat random row and column edits in LibreOffice and compare the references, run `node test/reference-moves.mjs`. It needs `soffice` on PATH and the `uno` module of Python.

To recalculate uncached table totals in a local English-language LibreOffice installation, run `node test/table-calculation.mjs "$reference"` with `soffice` on PATH.

For an optional independent streaming reader check, install XlsxWriter 3.2.9 in the same virtual environment and run `python3 test/reader-input.py` offline.

For an optional independent drawing check, install Pillow 13.0.0 in the same virtual environment and run `python3 test/image-readback.py` offline.

With the npm cache populated, `sh test/packed.sh` installs the tarball offline and verifies a TypeScript consumer, Node and the consumer bundle and all four browser scripts in a VM. The project pins esbuild as a development dependency. Pass additional Node executable paths as arguments. For an optional real browser test, install Python Playwright separately and set the path to a local Chromium executable.

```sh
EXCELTS_CHROMIUM=/usr/bin/chromium sh test/packed.sh
```

Set `EXCELTS_PACK_OUT` to a new local filename ending in `.tgz` when running `test/packed.sh` to retain the tested archive for an isolated migration pilot. A file at that path is never overwritten.

For changes to the entry points of the package, run [test/jest.mjs](test/jest.mjs) with the archive in folders with Jest 28, 29 and 30. The head of the script has the commands.

For runtime dependency changes, compare [clean installs](docs/DEPENDENCIES.md) and run `npm audit --ignore-scripts` and `npm outdated --omit=dev`. Check the installed package as well as the lockfile. Use `node test/probes/zip.mjs .` after a zip.js update.

For dependency changes, a local Trivy installation with a previously downloaded vulnerability database can scan the lockfile. Refresh the database when online before relying on the result for a release.

```sh
trivy fs --scanners vuln --offline-scan --skip-db-update --skip-java-db-update --severity HIGH,CRITICAL --exit-code 1 .
```

### Upstream specs and sample workbooks

ExcelJS's own 4.4.0 specs and the XlsxWriter comparison workbooks are optional external checks. Clone them and install the spec dependencies listed in the ExcelJS checkout's `package.json` once. Later runs work offline:

```sh
reference="$HOME/.cache/excelts-reference"
git clone --depth 1 --branch v4.4.0 https://github.com/exceljs/exceljs "$reference/exceljs"
git clone --depth 1 https://github.com/jmcnamara/XlsxWriter "$reference/XlsxWriter"
npm install --prefix "$reference/specs" --ignore-scripts --no-audit --no-fund mocha@^7.2.0 chai@^4.2.0 chai-datetime@^1.7.0 chai-xml@^0.3.2 dirty-chai@^2.0.1 express@^4.16.4 got@^9.0.0 archiver@^5.0.0 dayjs@^1.8.34 fast-csv@^4.3.1 jszip@^3.10.1 readable-stream@^3.6.0 saxes@^5.0.1 tmp@^0.2.0 unzipper@^0.10.11 uuid@^8.3.0
node test/upstream-specs.mjs "$reference/exceljs" "$reference/specs"
node test/corpus.mjs "$reference" "$reference/exceljs/spec/integration/data" "$reference/XlsxWriter/xlsxwriter/test/comparison"
"$reference/reader/bin/python" test/resave-readback.py "$reference/exceljs/spec/integration/data" "$reference/XlsxWriter/xlsxwriter/test/comparison"
"$reference/reader/bin/python" test/kept-parts.py "$reference/exceljs/spec/integration/data" "$reference/XlsxWriter/xlsxwriter/test/comparison"
node test/chart-files.mjs "$reference/XlsxWriter/xlsxwriter/test/comparison/xlsx_files"
```

Run all five after `npm run build`. The first lists known differences and fails on anything else, including an incomplete run. Add `--reference` to run the specs against ExcelJS as a control. The second opens each workbook with both libraries, then saves and reloads it with ExcelTS. The third saves each workbook with ExcelTS and fails if openpyxl finds content missing or changed in the copy, apart from the differences listed in the script. It compares pictures only when Pillow is installed. The fourth compares the XML of every chart, shape and pivot table before and after the save. The fifth builds charts of Excel again with `addChart` and compares their XML and stored values. Keep both checkouts outside the repository.

## Hosted verification

Pushes and pull requests do not start GitHub Actions. Reserve **Actions → Manual verification → Run workflow** for releases or important checks that require a hosted runner. The default uses one Node 24 job with openpyxl. Select `full_matrix` to add Node 22 and 26. Each job has a 10-minute timeout. The workflow only verifies the code and never publishes a package.
