// ExcelJS 4.4.0 README, Rows and Add Rows. Separate handles replace repeated
// declarations and a seeded E4 supplies the Kyle value referenced by the example.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
const date = new Date('2024-02-29T12:00:00Z');
function keys(sheet) {
  sheet.columns = [{ key: 'id' }, { key: 'name' }, { key: 'dob' }];
}
function rowsExample(sheet) {
  keys(sheet);
  assert.equal(sheet.lastRow, undefined);
  const row = sheet.getRow(5);
  const selected = sheet.getRows(5, 2);
  assert.equal(selected[0], row);
  assert.equal(selected[1], sheet.lastRow);
  for (const n of [0, -1]) assert.equal(sheet.getRows(5, n), undefined);
  row.height = 42.5;
  row.hidden = true;
  sheet.getRow(4).outlineLevel = 0;
  row.outlineLevel = 1;
  assert.equal(sheet.getRow(4).collapsed, false);
  assert.equal(row.collapsed, true);
  row.getCell(1).value = 5;
  row.getCell('name').value = 'Zeb';
  row.getCell('C').value = date;
  sheet.getCell('E4').value = 'Kyle';
  assert.equal(sheet.getRow(4).values[5], 'Kyle');
  selected[1].values = [1, 2, 3];
  const sparse = sheet.getRow(7);
  sparse.values = [, , , , , 7, , , , , 'Hello, World!'];
  assert.equal(sparse.getCell(1).value, null);
  const record = sheet.getRow(8);
  record.values = { id: 13, name: 'Thing 1', dob: date };
  record.addPageBreak();
  const occupied = [];
  sheet.eachRow((r, n) => occupied.push(n));
  assert.deepEqual(occupied, [4, 5, 6, 7, 8]);
  const all = [];
  sheet.eachRow({ includeEmpty: true }, (r, n) => all.push(n));
  assert.deepEqual(all, [1, 2, 3, 4, 5, 6, 7, 8]);
  const cells = [];
  sparse.eachCell((cell, n) => cells.push(n));
  assert.deepEqual(cells, [5, 10]);
  const expanded = [];
  sparse.eachCell({ includeEmpty: true }, (cell, n) => expanded.push(n));
  assert.deepEqual(expanded, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
  record.commit();
}
function checkRows(sheet) {
  const row = sheet.getRow(5);
  assert.deepEqual(
    [row.height, row.hidden, row.outlineLevel, row.collapsed],
    [42.5, true, 1, true],
  );
  assert.deepEqual(row.values, [, 5, 'Zeb', date]);
  assert.equal(sheet.getCell('E4').value, 'Kyle');
  assert.deepEqual(sheet.getRow(6).values, [, 1, 2, 3]);
  assert.deepEqual(sheet.getRow(7).values, [, , , , , 7, , , , , 'Hello, World!']);
  assert.deepEqual([sheet.getRow(7).cellCount, sheet.getRow(7).actualCellCount], [10, 2]);
  assert.deepEqual(sheet.getRow(8).values, [, 13, 'Thing 1', date]);
}

function addRowsExample(sheet) {
  keys(sheet);
  sheet.addRow({ id: 1, name: 'John Doe', dob: new Date(1970, 1, 1) });
  sheet.addRow({ id: 2, name: 'Jane Doe', dob: new Date(1965, 1, 7) });
  sheet.addRow([3, 'Sam', date]);
  const sparse = [, 4, , , , 'Kyle', , , , date];
  const row = sheet.addRow(sparse);
  row.height = 20;
  row.getCell(5).font = { bold: true };
  const copy = sheet.addRow(sparse, 'i');
  assert.equal(copy.number, 5);
  const batch = [[5, 'Bob', date], { id: 6, name: 'Barbara', dob: date }];
  const added = sheet.addRows(batch);
  assert.deepEqual(
    added.map((r) => r.number),
    [6, 7],
  );
  added[1].getCell(2).font = { italic: true };
  const styled = sheet.addRows(batch, 'i');
  assert.deepEqual(
    styled.map((r) => r.number),
    [8, 9],
  );
}
function checkAdded(sheet) {
  assert.deepEqual(sheet.getRow(1).values, [, 1, 'John Doe', new Date(1970, 1, 1)]);
  assert.deepEqual(sheet.getRow(2).values, [, 2, 'Jane Doe', new Date(1965, 1, 7)]);
  assert.deepEqual(sheet.getRow(3).values, [, 3, 'Sam', date]);
  for (const n of [4, 5]) {
    const row = sheet.getRow(n);
    assert.equal(row.height, 20);
    assert.equal(row.getCell(5).font.bold, true);
    assert.deepEqual(row.values, [, 4, , , , 'Kyle', , , , date]);
  }
  for (const n of [6, 8]) {
    assert.deepEqual(sheet.getRow(n).values, [, 5, 'Bob', date]);
    assert.deepEqual(sheet.getRow(n + 1).values, [, 6, 'Barbara', date]);
  }
  for (const n of [7, 8, 9]) assert.equal(sheet.getRow(n).getCell(2).font.italic, true);
}
for (const writer of libraries) {
  const book = new writer.Workbook();
  const rows = book.addWorksheet('Rows');
  const added = book.addWorksheet('Added');
  rowsExample(rows);
  addRowsExample(added);
  checkRows(rows);
  checkAdded(added);
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<brk\b[^>]*id="8"/);
  assert.ok(xml.includes('max="' + (writer === ExcelJS ? 16838 : 16383) + '"'));
  for (const reader of libraries) {
    const copy = await new reader.Workbook().xlsx.load(bytes);
    checkRows(copy.getWorksheet('Rows'));
    checkAdded(copy.getWorksheet('Added'));
    assert.deepEqual(
      copy.getWorksheet('Rows').rowBreaks,
      reader === ExcelJS ? [] : [{ id: 8, min: 0, max: 16383, man: 1 }],
    );
  }
  const stream = new writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = stream.addWorksheet('Stream');
  keys(sheet);
  const row = sheet.addRow({ id: 13, name: 'Thing 1', dob: date });
  row.commit();
  assert.deepEqual([row.cellCount, row.actualCellCount], [3, 3]);
  await stream.commit();
  const buffer = stream.stream.read();
  for (const reader of libraries) {
    const copy = await new reader.Workbook().xlsx.load(buffer);
    assert.deepEqual(copy.getWorksheet('Stream').getRow(1).values, [, 13, 'Thing 1', date]);
  }
}

function styles(lib, mode, range, value) {
  const sheet = new lib.Workbook().addWorksheet();
  sheet.getColumn(2).numFmt = '0.00';
  const previous = sheet.addRow([1, , , 4]);
  previous.font = { bold: true };
  previous.height = 19;
  if (range) {
    previous.getCell(4).value = value;
    sheet.mergeCells(range);
  }
  const rows = sheet.addRows(
    [
      [1, 2, 3, 4],
      [5, 6],
    ],
    mode,
  );
  return [previous, ...rows].map((row) => [
    row.number,
    row.height,
    row.cellCount,
    row.actualCellCount,
    ...Array.from({ length: 6 }, (_, i) => {
      // ExcelTS creates merge followers on demand. Inspect their effective style.
      const cell = range && row === previous && i >= 4 ? row.getCell(i + 1) : row.findCell(i + 1);
      return cell && [cell.value, cell.font?.bold, cell.numFmt];
    }),
  ]);
}
for (const mode of ['i', 'i+', 'n']) {
  for (const range of [undefined, 'D1:F1', 'D1:F2']) {
    for (const value of [null, 4]) {
      assert.deepEqual(
        styles(ExcelTS, mode, range, value),
        styles(ExcelJS, mode, range, value),
        JSON.stringify([mode, range, value]),
      );
    }
  }
}
for (const lib of libraries) {
  const sheet = new lib.Workbook().addWorksheet();
  const result = sheet.addRows([, [1], , undefined, , [2]]);
  assert.deepEqual(
    result.map((row) => row.values),
    [[, 1], [], [, 2]],
  );
}
console.log('Checked Rows and Add Rows, both writers, 18 style cases and sparse outer batches');
