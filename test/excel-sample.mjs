// Writes two workbooks with the features beyond ExcelJS, to be opened by hand in desktop Excel.
//
// Usage: node test/excel-sample.mjs <folder>
// Run from the repository root after npm run build. The second file has the password "excel".
//
// What to look for: both files open without a repair message. On Data, 2026 stands above Q1 and
// Q2, the regions run from East to West, F3 holds an arrow, the arrow beside it points to the
// right, and the print preview has one at the top left. Report has a table, two charts, a text box
// and an arrow. The pivot table on Pivot fills in with a grand total of 38.
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { crc32, deflateSync } from 'node:zlib';
import { Workbook } from '@thegu/excelts';

const [folder] = process.argv.slice(2);
if (!folder) throw new Error('Name the folder for the workbooks');

/** A blue picture with a white arrow that points up, so that a rotation shows. */
function arrow(width = 60, height = 40) {
  const uint32 = (...values) => {
    const bytes = Buffer.alloc(values.length * 4);
    values.forEach((value, index) => bytes.writeUInt32BE(value, index * 4));
    return bytes;
  };
  const chunk = (type, data) => {
    const body = Buffer.concat([Buffer.from(type), data]);
    return Buffer.concat([uint32(data.length), body, uint32(crc32(body))]);
  };
  const pixels = Buffer.alloc((width * 3 + 1) * height);
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++) {
      const head = y >= 6 && y < 20 && Math.abs(x - 30) <= y - 6;
      const shaft = y >= 20 && y < 34 && Math.abs(x - 30) <= 5;
      pixels.set(head || shaft ? [255, 255, 255] : [31, 78, 160], y * (width * 3 + 1) + 1 + x * 3);
    }
  return Buffer.concat([
    Buffer.from('89504e470d0a1a0a', 'hex'),
    chunk('IHDR', Buffer.concat([uint32(width, height), Buffer.from([8, 2, 0, 0, 0])])),
    chunk('IDAT', deflateSync(pixels)),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

const workbook = new Workbook();
const imageId = workbook.addImage({ extension: 'png', buffer: arrow() });

const data = workbook.addWorksheet('Data');
data.columns = [
  { header: 'Region', key: 'region', width: 14 },
  {
    header: '2026',
    children: [
      { header: 'Q1', key: 'q1', width: 10 },
      { header: 'Q2', key: 'q2', width: 10 },
    ],
  },
  { header: 'Total', key: 'total', width: 12 },
];
for (const number of [1, 2]) {
  data.getRow(number).font = { bold: true };
  data.getRow(number).alignment = { horizontal: 'center', vertical: 'middle' };
}
const sales = [
  ['West', 40, 55],
  ['North', 10, 35],
  ['South', 30, 20],
  ['East', 20, 45],
];
sales.forEach(([region, q1, q2], index) => {
  const row = index + 3;
  data.addRow({ region, q1, q2, total: { formula: `B${row}+C${row}`, result: q1 + q2 } });
});
data.sortRows('A3:D6', [{ column: 'A' }]);
data.getCell('F1').value = 'Picture in a cell';
data.getColumn(6).width = 18;
data.getRow(3).height = 32;
data.getCell('F3').value = { image: { imageId, altText: 'Arrow' } };
data.addImage(imageId, {
  tl: { col: 7, row: 2 },
  ext: { width: 90, height: 60 },
  rotation: 90,
  altText: 'Arrow to the right',
});
data.getCell('A3').note = 'A note on East';
data.headerFooter.oddHeader = '&L&G&CSample header';
data.headerFooter.pictures = { oddHeader: { left: { imageId, width: 45, height: 30 } } };

const report = workbook.addWorksheet('Report');
report.addTable({
  name: 'Stock',
  ref: 'A1',
  headerRow: true,
  columns: [
    { name: 'Item', width: 22 },
    { name: 'Count', width: 9 },
  ],
  rows: [
    ['Paper', 12],
    ['Pens', 40],
    ['Folders', 7],
  ],
});
const series = ['B', 'C', 'D'].map((column) => ({
  name: { ref: `Data!${column}2` },
  categories: 'Data!A3:A6',
  values: `Data!${column}3:${column}6`,
}));
report.addChart({ type: 'column', title: 'Sales by region', series }, 'D1:K16');
report.addChart({ type: 'pie', title: 'Total', series: [series[2]] }, 'L1:R16');
report.addShape({ textBox: true, text: 'A text box' }, 'A7:B10');
report.addShape({ type: 'rightArrow', text: 'An arrow' }, 'A12:B16');

const pivot = workbook.addWorksheet('Pivot');
pivot.addRows([
  ['Region', 'Item', 'Sales'],
  ['North', 'Paper', 5],
  ['South', 'Paper', 7],
  ['North', 'Pens', 11],
  ['South', 'Pens', 13],
  ['North', 'Paper', 2],
]);
pivot.addPivotTable({
  ref: 'F3',
  source: 'Pivot!A1:C6',
  rows: ['Region'],
  columns: ['Item'],
  values: [{ field: 'Sales' }],
});

const plain = join(folder, 'excelts-sample.xlsx');
const secret = join(folder, 'excelts-sample-password.xlsx');
await workbook.xlsx.writeFile(plain);
await workbook.xlsx.writeFile(secret, { password: 'excel' });

const copy = new Workbook();
await copy.xlsx.readFile(secret, { password: 'excel' });
assert.deepEqual(
  copy.worksheets.map((sheet) => [
    sheet.getImages().length,
    sheet.getCharts().length,
    sheet.getShapes().length,
    sheet.getPivotTables().length,
  ]),
  [
    [1, 0, 0, 0],
    [0, 2, 2, 0],
    [0, 0, 0, 1],
  ],
);
console.log(`Open ${plain} and ${secret} in Excel. The password of the second is "excel".`);
