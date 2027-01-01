# Runtime dependencies

ExcelTS has three direct runtime dependencies. Each installs without additional runtime packages. ExcelJS is used only for compatibility tests in a separate project.

| Package                                                        | Role                                                       | ExcelTS 0.1.2 on npm | Current checkout |
| -------------------------------------------------------------- | ---------------------------------------------------------- | -------------------: | ---------------: |
| [@zip.js/zip.js](https://www.npmjs.com/package/@zip.js/zip.js) | Read and validate XLSX archives with the native ZIP reader |               2.27.0 |           2.33.0 |
| [fflate](https://www.npmjs.com/package/fflate)                 | Write ZIP records and compress workbook content            |                0.8.4 |            0.8.4 |
| [sax](https://www.npmjs.com/package/sax)                       | Parse XML with namespace and entity checks                 |                2.0.1 |            2.0.1 |

The exact versions are in [package.json](../package.json). The [reader design](READER.md) explains why the ZIP reader and writer use different packages. The [browser scripts](GUIDE.md#use-a-browser-script) include their dependencies and license notices.

## Clean install comparison

Separate empty projects on Linux x64, Node 24.22.3 and npm 11.19.1 on 2027-01-01 gave the following results.

| Installed library    | Direct | Transitive only | Total installed | Distinct package names |
| -------------------- | -----: | --------------: | --------------: | ---------------------: |
| @thegu/excelts 0.1.2 |      3 |               0 |               3 |                      3 |
| exceljs 4.4.0        |      9 |             184 |             193 |                    170 |

Direct counts the entries in the library's `dependencies`. Total installed counts physical package directories, excluding the empty project and the library itself. The remaining installations are transitive, including nested copies. Distinct names count each package once across versions and locations. Neither library's development tools are included.

A project with other dependencies can share packages and produce a different count. Resolution also depends on npm, the platform and the date. Package count alone says little about bundle size, runtime speed or security. See the [benchmarks](BENCHMARKS.md#mixed-worksheet-imports) for measured performance.

## Reproduce the counts

Run this in a POSIX shell with Node and npm. Each install uses a new folder and leaves its lockfile there for inspection.

```sh
work=$(mktemp -d)
echo "$work"
for spec in @thegu/excelts@0.1.2 exceljs@4.4.0; do
  (
    set -e
    mkdir "$work/${spec##*/}"
    cd "$work/${spec##*/}"
    echo '{"private":true}' > package.json
    npm install --save-exact --ignore-scripts --omit=dev --no-audit --no-fund "$spec"
    npm ls --all --omit=dev --parseable > installed.txt
    node <<'JS'
const fs = require('node:fs')
const path = require('node:path')
const [name] = Object.keys(require('./package.json').dependencies)
const library = path.resolve('node_modules', name)
const direct = Object.keys(require(path.join(library, 'package.json')).dependencies).length
const paths = fs.readFileSync('installed.txt', 'utf8').trim().split(/\r?\n/)
const deps = paths.filter(p => p !== process.cwd() && p !== library)
const names = new Set(deps.map(p => require(path.join(p, 'package.json')).name))
console.log(name, { direct, transitive: deps.length - direct, total: deps.length, names: names.size })
JS
  )
done
```

## When updating an archive or XML dependency

Run `npm outdated --omit=dev` to check version availability and `npm audit --ignore-scripts` for known advisories. A newer version alone does not establish a security issue. Check the [package manifest](../test/package-contents.mjs), [reader tests](../test/reader.test.mjs), [packed consumers](../test/packed.sh) and [workbook corpus](../test/corpus.mjs) before releasing. Keep the original measurements tied to their published versions.
