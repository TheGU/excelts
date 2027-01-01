# ExcelTS

Read, edit and write XLSX and CSV files in Node.js and the browser. ExcelTS is a TypeScript library for applications that use the [ExcelJS 4.4.0](https://github.com/exceljs/exceljs/tree/v4.4.0) API. It works independently of ExcelJS.

**Three runtime dependencies, zero transitive dependencies.** ExcelTS uses zip.js to read ZIP archives, fflate to write them and sax to parse XML.

| Clean production install | Direct dependencies | Total installed dependencies |
| ------------------------ | ------------------: | ---------------------------: |
| ExcelTS 0.1.2            |                   3 |                            3 |
| ExcelJS 4.4.0            |                   9 |                          193 |

The total includes direct and transitive packages, counting separate installations of the same package. Counts can vary by npm version and resolution date. [See the method and reproduce the comparison](https://github.com/TheGU/excelts/blob/main/docs/DEPENDENCIES.md).

Use ExcelTS to build reports with grouped column headers, sorted rows, charts, shapes and pivot tables. You can also fill an existing template, encrypt a workbook or stream rows in Node.js and the browser.

**[Guide](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md)** · [Migration notes](#move-from-exceljs) · [Benchmarks](https://github.com/TheGU/excelts/blob/main/docs/BENCHMARKS.md#mixed-worksheet-imports) · [Changelog](https://github.com/TheGU/excelts/blob/main/CHANGELOG.md)

## Install

```sh
npm install @thegu/excelts
```

ExcelTS runs in modern browsers and on Node.js 22.13 or later. Type declarations are included. Before 1.0, a new minor version can change the API. See the [latest npm release](https://www.npmjs.com/package/@thegu/excelts) and [roadmap](https://github.com/TheGU/excelts/blob/main/docs/ROADMAP.md).

## Quick start

```js
import { Workbook } from '@thegu/excelts';

const workbook = new Workbook();
const sheet = workbook.addWorksheet('Users');
sheet.columns = [
  { header: 'ID', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 30 },
];
sheet.addRow({ id: 1, name: 'John' });
sheet.addRow([2, 'Lin']);
sheet.getCell('B3').value = 'Lin Chen';
await workbook.xlsx.writeFile('users.xlsx');

const copy = new Workbook();
await copy.xlsx.readFile('users.xlsx');
console.log(copy.getWorksheet('Users').getCell('B2').value); // John
```

`writeBuffer()` and `load(bytes)` do the same without a file. `require('@thegu/excelts')` works too.

## Reports

Group columns below a shared header, sort the rows and add a chart:

```js
import { Workbook } from '@thegu/excelts';

const workbook = new Workbook();
const sheet = workbook.addWorksheet('Sales');
sheet.columns = [
  { header: 'Region', key: 'region', width: 14 },
  {
    header: '2026',
    children: [
      { header: 'Q1', key: 'q1', width: 10 },
      { header: 'Q2', key: 'q2', width: 10, style: { numFmt: '#,##0' } },
    ],
  },
];
sheet.addRow({ region: 'West', q1: 40, q2: 55 });
sheet.addRow({ region: 'East', q1: 20, q2: 45 });
sheet.getRow(1).font = { bold: true };

// Rows 1 and 2 hold the headers.
sheet.sortRows('A3:C4', [{ column: 'A' }]);
sheet.addChart(
  {
    type: 'column',
    title: 'Sales by region',
    series: [
      { name: { ref: 'B2' }, categories: 'A3:A4', values: 'B3:B4' },
      { name: { ref: 'C2' }, categories: 'A3:A4', values: 'C3:C4' },
    ],
  },
  'E1:L16',
);
await workbook.xlsx.writeFile('sales.xlsx');
```

More in the guide: [formats](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#formatted-reports), [sorting](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#sorting-rows), [charts](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#charts), [shapes](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#add-shapes-and-text-boxes), [print settings](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#display-and-print-settings).

### Tables and pivot tables

```js
import { Workbook } from '@thegu/excelts';

const workbook = new Workbook();
workbook.addWorksheet('Data').addTable({
  name: 'Orders',
  ref: 'A1',
  columns: [{ name: 'Region', width: 14 }, { name: 'Item', width: 20 }, { name: 'Amount' }],
  rows: [
    ['East', 'Paper', 120],
    ['West', 'Paper', 80],
    ['East', 'Pens', 35],
  ],
});
workbook.addWorksheet('Summary').addPivotTable({
  ref: 'A3',
  source: { table: 'Orders' },
  rows: ['Region'],
  columns: ['Item'],
  values: [{ field: 'Amount', function: 'sum' }],
});
await workbook.xlsx.writeFile('orders.xlsx');
```

Excel calculates the pivot table when it opens the file. See [tables](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#tables) and [pivot tables](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#add-a-pivot-table).

### Fill in a template

Charts, shapes and pivot tables that you made in Excel stay in the file:

```js
import { Workbook } from '@thegu/excelts';

const template = new Workbook();
await template.xlsx.readFile('sales.xlsx');
template.getWorksheet('Sales').getCell('B3').value = 65;
await template.xlsx.writeFile('sales-may.xlsx');
```

Keep the original file. Macros, form controls, slicers and other [content that ExcelTS cannot hold](https://github.com/TheGU/excelts/blob/main/docs/READER.md#preservation-and-errors) are lost when you save.

## Passwords

```js
import { Workbook } from '@thegu/excelts';

const workbook = new Workbook();
await workbook.xlsx.readFile('sales.xlsx');
await workbook.xlsx.writeFile('secret.xlsx', { password: 'open sesame' });
await workbook.xlsx.readFile('secret.xlsx', { password: 'open sesame' });
```

The file is encrypted as in current Excel. Nobody can recover a lost password. See [passwords](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#open-and-save-files-with-a-password).

## Large files

Use the streaming API when you can process rows in order. Commit each row to release it. Shared strings, styles and other workbook metadata can still use memory.

```js
import { stream } from '@thegu/excelts';

const writer = new stream.xlsx.WorkbookWriter({ filename: 'rows.xlsx' });
const sheet = writer.addWorksheet('Rows');
for (let i = 1; i <= 100000; i++) sheet.addRow([i, 'Row ' + i]).commit();
await writer.commit();

let sum = 0;
for await (const part of new stream.xlsx.WorkbookReader('rows.xlsx'))
  for await (const row of part) sum += row.getCell(1).value;
console.log(sum); // 5000050000
```

See [writing](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#write-a-large-xlsx-file) and [reading](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#read-xlsx-rows).

For uploads, set [read limits](https://github.com/TheGU/excelts/blob/main/docs/READER.md#default-budgets) appropriate to the application and isolate untrusted files. The defaults allow large reports.

## CSV

```js
import { Workbook } from '@thegu/excelts';

const workbook = new Workbook();
await workbook.xlsx.readFile('users.xlsx');
await workbook.csv.writeFile('users.csv', { sheetName: 'Users' });
const sheet = await new Workbook().csv.readFile('users.csv');
console.log(sheet.rowCount); // 3
```

See [CSV files and streams](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#csv-files-and-streams).

## Browser

Bundlers pick the browser build of `import { Workbook } from '@thegu/excelts'` on their own. Without a bundler, serve `node_modules/@thegu/excelts/dist/excelts.min.js`:

```html
<script src="./excelts.min.js"></script>
<input type="file" id="file" />
<script type="module">
  document.querySelector('#file').onchange = async ({ target }) => {
    const workbook = new ExcelTS.Workbook();
    await workbook.xlsx.load(await target.files[0].arrayBuffer());
    console.log(workbook.worksheets.map((sheet) => sheet.name));
  };
</script>
```

See [the browser script](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#use-a-browser-script).

## Move from ExcelJS

1. Install `@thegu/excelts` alongside `exceljs` and change imports in one workflow at a time.
2. Review the [differences from ExcelJS 4.4.0](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#differences-from-exceljs-440). Compare parsed values on the same inputs, including dates, cached formulas and literal text escapes.
3. Keep the originals and check exported files in Excel. Test large files with your own upload limits and memory budget. Remove ExcelJS when your application no longer imports it.

In a [100,000-row benchmark](https://github.com/TheGU/excelts/blob/main/docs/BENCHMARKS.md#mixed-worksheet-imports) with 1.95 million verified values, the median streaming read took 8.39 s with ExcelTS 0.1.2 and 9.23 s with ExcelJS 4.4.0. The timing ranges overlapped. Results depend on workbook contents and the reader options.

A TypeScript project that compiles to CommonJS works with `"module": "nodenext"` from TypeScript 5.8 on, or with the older `"moduleResolution": "node"` if `skipLibCheck` is on. `"module": "node16"` reports an error for the import.

Jest 28 and later need no settings. See [the guide](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#test-with-jest) for the environment `jsdom`.

## Contributing and security

Report errors and ideas as [issues](https://github.com/TheGU/excelts/issues), and security problems [in private](https://github.com/TheGU/excelts/blob/main/SECURITY.md). [CONTRIBUTING](https://github.com/TheGU/excelts/blob/main/CONTRIBUTING.md) explains how to build and check the project.

## License

[MIT](https://github.com/TheGU/excelts/blob/main/LICENSE). ExcelTS follows the public API and the documented behavior of ExcelJS, which Guyon Roche and its contributors publish under the MIT license. The project is not affiliated with ExcelJS or with Microsoft. Excel is a trademark of Microsoft.
