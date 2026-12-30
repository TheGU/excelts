# ExcelTS

Read, edit and write XLSX and CSV files in Node.js and the browser. ExcelTS is written in TypeScript and has the API of [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0, so most programs only change the import. It does not contain or need ExcelJS.

ExcelTS adds what reports often need:

- Headers above several columns, column widths in table definitions, and sorted rows
- Charts, shapes, text boxes and pivot tables
- Templates made in Excel, whose charts, shapes and pivot tables stay when you save
- Files with a password, and pictures in cells, headers and footers
- Large files as streams, also in the browser

**[Guide](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md)** · [Differences from ExcelJS](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#differences-from-exceljs-440) · [Changelog](https://github.com/TheGU/excelts/blob/main/CHANGELOG.md)

Version 0.1 is the first release. Until 1.0, a new minor version can change the API.

## Install

```sh
npm install @thegu/excelts
```

ExcelTS needs Node.js 22.13 or later, or a current browser. Type declarations are included.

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

The streaming writer and reader keep only a small part of the rows in memory:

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

1. Run `npm install @thegu/excelts` and change `exceljs` to `@thegu/excelts` in the imports. ExcelJS can stay installed while you compare.
2. Read the [differences from ExcelJS](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#differences-from-exceljs-440). Most of them correct files that Excel would repair or show wrongly.
3. Compare the files of both versions in Excel, and keep the originals of files that you load and save again.

A TypeScript project that compiles to CommonJS works with `"module": "nodenext"` from TypeScript 5.8 on, or with the older `"moduleResolution": "node"` if `skipLibCheck` is on. `"module": "node16"` reports an error for the import.

Jest 28 and later need no settings. See [the guide](https://github.com/TheGU/excelts/blob/main/docs/GUIDE.md#test-with-jest) for the environment `jsdom`.

## Contributing and security

Report errors and ideas as [issues](https://github.com/TheGU/excelts/issues), and security problems [in private](https://github.com/TheGU/excelts/blob/main/SECURITY.md). [CONTRIBUTING](https://github.com/TheGU/excelts/blob/main/CONTRIBUTING.md) explains how to build and check the project.

## License

[MIT](https://github.com/TheGU/excelts/blob/main/LICENSE). ExcelTS follows the public API and the documented behavior of ExcelJS, which Guyon Roche and its contributors publish under the MIT license. The project is not affiliated with ExcelJS or with Microsoft. Excel is a trademark of Microsoft.
