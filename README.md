# ExcelTS

ExcelTS is an early TypeScript implementation of common [ExcelJS](https://github.com/exceljs/exceljs) workflows. It currently creates small XLSX reports in memory. The package is private in `package.json` to prevent accidental publication.

## Try it locally

Use Node.js 22.13+ and npm. From the repository root run `npm ci --ignore-scripts` and `npm run check`. Save the example as `example.mjs` in the root and run `node example.mjs`. It writes `users.xlsx` in the current directory.

```js
import ExcelTS from 'excelts';

const book = new ExcelTS.Workbook();
const sheet = book.addWorksheet('Users');
sheet.columns = [
  { header: 'ID', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 30 },
];
sheet.addRow({ id: 1, name: 'John' });
sheet.addRow([2, 'Lin']);
sheet.getCell('B3').value = 'Lin Chen';

await book.xlsx.writeFile('users.xlsx');
```

Named imports (`import { Workbook } from 'excelts'`) and modern Node `require('excelts')` use the same build. Use `await book.xlsx.writeBuffer()` for a `Uint8Array`.

## Current scope

| Area        | Behavior                                                                                                                                                                                          |
| ----------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Workbook    | Add, remove and iterate sheets. Look up by ID or exact name. Names are unique ignoring case. Invalid names and names over 31 UTF-16 code units are rejected.                                      |
| Worksheet   | Look up columns by key, letter or number and edit widths. Add or replace rows by object or array. Access row ranges with `getRows`. Get cells by A1 address or one-based row and column.          |
| Values      | Strings, finite numbers, booleans and null. Empty text is distinct from a blank cell. Strings beginning with `=` stay text. Excel may round long numbers, so use text for long identifiers.       |
| Sparse data | Arrays with a hole at index zero use one-based indexes. Rows return one-based sparse values. Iteration visits populated entries in coordinate order. Passing `{ includeEmpty: true }` fills gaps. |
| Output      | Buffered XLSX with shared strings and multiple sheets. Writing requires at least one sheet. XML generation and ZIP compression occupy the calling thread.                                         |

This subset does not support loading files, styles, dates, formulas, CSV, streaming or the full ExcelJS API. The browser bundle passed a local VM check. Browser applications remain untested. The built-in file adapter targets Node. Reader behavior can differ for control characters encoded with OOXML escapes.

See the [compatibility matrix](docs/COMPATIBILITY.md) for examples, differences from ExcelJS 4.4.0 and reproducible checks. [Benchmarks](docs/BENCHMARKS.md) cover both dense and sparse exports.

## Contributing and resuming

Start with [AGENTS.md](AGENTS.md), [current handoff](docs/HANDOFF.md), [roadmap](docs/ROADMAP.md) and [architecture decisions](docs/ARCHITECTURE.md). The project uses the MIT license. ExcelJS 4.4.0 serves as an external reference.

## Local verification

Run `npm run check` for routine changes. It checks formatting, builds JavaScript and declarations, runs the Node tests and type-checks a consumer. With dependencies installed it works offline. A clean checkout can also use `npm ci --offline --ignore-scripts` if the npm cache already contains the locked packages.

For XLSX changes, set up the reference readers once outside the repository. These setup commands use the network. The ExcelJS installation is optional and isolated from the package dependencies.

```sh
reference="$HOME/.cache/excelts-reference"
python3 -m venv "$reference/reader"
"$reference/reader/bin/python" -m pip install openpyxl==3.1.5 et-xmlfile==2.0.0
npm install --prefix "$reference" --ignore-scripts --no-audit --no-fund exceljs@4.4.0
```

Run the checks offline from the repository root in a POSIX shell. The first check includes `npm run check` and the openpyxl readback. The second compares the same synthetic workbook with ExcelJS.

```sh
reference="$HOME/.cache/excelts-reference"
. "$reference/reader/bin/activate"
npm run verify:local
node test/compare.mjs "$reference"
```

For dependency changes, a local Trivy installation with a previously downloaded vulnerability database can scan the lockfile. Refresh the database when online before relying on the result for a release.

```sh
trivy fs --scanners vuln --offline-scan --skip-db-update --skip-java-db-update --severity HIGH,CRITICAL --exit-code 1 .
```

## Hosted verification

Pushes and pull requests do not start GitHub Actions. Reserve **Actions → Manual verification → Run workflow** for releases or important checks that require a hosted runner. The default uses one Node 24 job with openpyxl. Select `full_matrix` to add Node 22 and 26. Each job has a 10-minute timeout. The workflow only verifies the code and never publishes a package.
