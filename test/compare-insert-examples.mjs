// ExcelJS 4.4.0 README, Insert Rows and Splice.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, ExcelTS];
const date = new Date('2024-02-29T12:00:00Z');

function build(lib) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet('Inserts');
  sheet.columns = [{ key: 'id' }, { key: 'name' }, { key: 'dob' }];
  const sparse = [, 4, , , , 'Kyle', , , , date];
  const batch = [[5, 'Bob', date], { id: 6, name: 'Barbara', dob: date }];
  for (const [value, mode] of [
    [{ id: 1, name: 'John Doe', dob: new Date(1970, 1, 1) }],
    [{ id: 2, name: 'Jane Doe', dob: new Date(1965, 1, 7) }],
    [[3, 'Sam', date]],
    [sparse],
    [sparse, 'i'],
    [sparse, 'o'],
  ]) {
    const row = sheet.insertRow(1, value, mode);
    assert.equal(row, sheet.getRow(1));
  }
  for (const mode of ['n', 'i', 'o']) {
    const rows = sheet.insertRows(1, batch, mode);
    assert.deepEqual(
      rows.map((r) => r.number),
      [1, 2],
    );
    assert.equal(rows[1], sheet.getRow(2));
  }
  return book;
}
function data(sheet) {
  const rows = [];
  sheet.eachRow((row, n) => rows.push([n, row.values, row.actualCellCount]));
  return rows;
}
const books = libraries.map(build);
for (let step = 0; step <= 4; step++) {
  for (const book of books) {
    const sheet = book.getWorksheet();
    if (step === 1) assert.equal(sheet.spliceRows(4, 3), undefined);
    if (step === 2)
      assert.equal(
        sheet.spliceRows(3, 1, [1, 2, 3, 4, 5], ['one', 'two', 'three', 'four', 'five']),
        undefined,
      );
    if (step === 3) assert.equal(sheet.getRow(3).splice(3, 2), undefined);
    if (step === 4)
      assert.equal(sheet.getRow(3).splice(4, 1, 'new value 1', 'new value 2'), undefined);
  }
  const expected = data(books[0].getWorksheet());
  for (const book of books) {
    const sheet = book.getWorksheet();
    assert.deepEqual(data(sheet), expected);
    assert.equal(sheet.rowCount, [12, 9, 10, 10, 10][step]);
    if (step === 4)
      assert.deepEqual(sheet.getRow(3).values, [, 1, 2, 5, 'new value 1', 'new value 2']);
    const bytes = await book.xlsx.writeBuffer();
    for (const reader of libraries) {
      const copy = (await new reader.Workbook().xlsx.load(bytes)).getWorksheet();
      assert.deepEqual(data(copy), expected);
    }
  }
}

function styled(lib, mode, single) {
  const sheet = new lib.Workbook().addWorksheet();
  sheet.getColumn(2).numFmt = '0.00';
  for (let n = 1; n <= 3; n++) {
    const source = sheet.addRow([n, , , n]);
    source.height = 18 + n;
    source.font = { name: 'Source' + n };
    source.getCell(4).font = { italic: true };
  }
  const added = single
    ? [sheet.insertRow(2, [4, 5], mode)]
    : sheet.insertRows(
        2,
        [
          [4, 5],
          [6, 7],
        ],
        mode,
      );
  return added.map((row) => [
    row.number,
    row.height,
    row.cellCount,
    row.actualCellCount,
    ...[1, 2, 3, 4].map((n) => {
      const cell = row.findCell(n);
      return cell && [cell.value, cell.font?.name, cell.font?.italic, cell.numFmt];
    }),
  ]);
}
if (!referenceOnly) {
  for (const mode of ['i', 'i+', 'o', 'o+']) {
    for (const single of [false, true]) {
      assert.deepEqual(styled(ExcelTS, mode, single), styled(ExcelJS, mode, single), mode);
    }
  }
}
for (const lib of libraries) {
  const sheet = new lib.Workbook().addWorksheet();
  assert.deepEqual(sheet.insertRows(1, []), lib === ExcelJS ? undefined : []);
  const original = sheet.addRow([1]);
  original.height = 19;
  const plain = sheet.insertRow(1, [2], 'n');
  assert.equal(plain.height, 19);
  assert.equal(sheet.getRow(2).height, 19);
  for (const mode of ['i', 'i+']) {
    const group = sheet.workbook.addWorksheet();
    group.getCell('B1').font = { bold: true };
    group.mergeCells('B1:D2');
    const row = group.insertRow(3, [1, 2, 3, 4], mode);
    assert.equal(row.getCell(3).font.bold, true);
    assert.equal(row.getCell(3).isMerged, false);
    assert.equal(row.getCell(3).value, 3);
  }
}

// Row heights follow ExcelJS 4.4.0's physical-position behavior for inserts and
// replacements, including sparse positions and rows with no explicit height.
function heightSheet(sheet) {
  for (const [number, height] of [
    [1, 11],
    [2, 22],
    [3, 33],
    [4, 44],
    [8, 88],
  ]) {
    sheet.getRow(number).values = [number];
    sheet.getRow(number).height = height;
  }
  return sheet;
}
function heights(sheet, end) {
  return Array.from({ length: end }, (_, index) => sheet.findRow(index + 1)?.height);
}
const heightCases = [
  [
    'single omitted',
    (s) => s.insertRow(3, [9]),
    [11, 22, 33, 33, 44, undefined, undefined, undefined, 88],
  ],
  ...['n', 'i', 'o'].map((mode) => [
    `single ${mode}`,
    (s) => s.insertRow(3, [9], mode),
    mode === 'i'
      ? [11, 22, 22, 33, 44, undefined, undefined, undefined, 88]
      : [11, 22, 33, 33, 44, undefined, undefined, undefined, 88],
  ]),
  [
    'batch omitted sparse',
    (s) => s.insertRows(3, [[9], , [10]]),
    [11, 22, 33, 44, undefined, 33, 44, undefined, undefined, undefined, 88],
  ],
  ...['n', 'i', 'o'].map((mode) => [
    `batch ${mode}`,
    (s) => s.insertRows(3, [[9], , [10]], mode),
    mode === 'i'
      ? [11, 22, 22, 22, 22, 33, 44, undefined, undefined, undefined, 88]
      : [11, 22, 33, 44, undefined, 33, 44, undefined, undefined, undefined, 88],
  ]),
  [
    'missing predecessor',
    (s) => s.insertRow(8, [9], 'i'),
    [11, 22, 33, 44, undefined, undefined, undefined, 88, 88],
  ],
  ['shrinking', (s) => s.spliceRows(2, 2, [90]), [11, 22, 44, undefined, undefined, undefined, 88]],
  [
    'growing',
    (s) => s.spliceRows(2, 1, [90], [91], [92]),
    [11, 22, 33, 44, 33, 44, undefined, undefined, undefined, 88],
  ],
  [
    'equal',
    (s) => s.spliceRows(2, 2, [90], [91]),
    [11, 22, 33, 44, undefined, undefined, undefined, 88],
  ],
  [
    'past end',
    (s) => s.spliceRows(8, 2, [90]),
    [11, 22, 33, 44, undefined, undefined, undefined, undefined],
  ],
];

for (const Writer of libraries) {
  const book = new Writer.Workbook();
  for (const [label, mutate, expected] of heightCases) {
    const sheet = heightSheet(book.addWorksheet(label));
    mutate(sheet);
    assert.deepEqual(heights(sheet, expected.length), expected, label + ' before save');
  }
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    for (const [label, , expected] of heightCases) {
      const sheet = copy.getWorksheet(label);
      assert.equal(sheet.rowCount, expected.length, label);
      assert.deepEqual(heights(sheet, expected.length), expected, label + ' after reload');
    }
  }
}
console.log(
  `Checked insertion, splice and merged examples and ${heightCases.length} height cases in ${6 * libraries.length ** 2} transfers`,
);
