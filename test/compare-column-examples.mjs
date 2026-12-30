// ExcelJS 4.4.0 README, Columns. Compare the same sheet before and after both splices.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];

function example(lib) {
  const book = new lib.Workbook();
  const s = book.addWorksheet('Columns');
  s.columns = [
    { header: 'Id', key: 'id', width: 10 },
    { header: 'Name', key: 'name', width: 32 },
    { header: 'D.O.B.', key: 'DOB', width: 10, outlineLevel: 1 },
  ];
  assert.equal(s.getColumn('id'), s.getColumn(1));
  assert.equal(s.getColumn('B'), s.getColumn('name'));
  const dob = s.getColumn(3);
  assert.equal(s.getColumn('DOB'), dob);
  dob.header = 'Date of Birth';
  assert.equal(s.getCell('C1').value, 'Date of Birth');
  dob.header = ['Date of Birth', 'A.K.A. D.O.B.'];
  dob.key = 'dob';
  assert.equal(s.getColumnKey('DOB'), undefined);
  assert.equal(s.getColumn('dob'), dob);
  dob.width = 15;
  dob.hidden = true;
  s.getColumn(4).outlineLevel = 0;
  s.getColumn(5).outlineLevel = 1;
  assert.equal(s.getColumn(4).collapsed, false);
  assert.equal(s.getColumn(5).collapsed, true);
  for (const includeEmpty of [false, true]) {
    const visited = [];
    const visit = (cell, n) => visited.push([n, cell.address, cell.value]);
    if (includeEmpty) dob.eachCell({ includeEmpty }, visit);
    else dob.eachCell(visit);
    assert.deepEqual(visited, [
      [1, 'C1', 'Date of Birth'],
      [2, 'C2', 'A.K.A. D.O.B.'],
    ]);
  }
  s.getColumn(6).values = [1, 2, 3, 4, 5];
  s.getColumn(7).values = [, , 2, 3, , 5, , 7, , , , 11];
  assert.deepEqual(s.getColumn(7).values, [, , 2, 3, , 5, , 7, , , , 11]);
  return book;
}

const books = libraries.map(example);
function values(sheet) {
  const cells = [];
  sheet.eachRow((row) => row.eachCell((cell) => cells.push([cell.address, cell.value])));
  return cells;
}
for (let step = 0; step < 3; step++) {
  if (step === 1) for (const book of books) book.getWorksheet().spliceColumns(3, 2);
  if (step === 2)
    for (const book of books)
      book
        .getWorksheet()
        .spliceColumns(3, 1, [1, 2, 3, 4, 5], ['one', 'two', 'three', 'four', 'five']);
  const expected = values(books[0].getWorksheet());
  const populated = [5, 4, 6][step];
  for (const [index, book] of books.entries()) {
    const sheet = book.getWorksheet();
    const bound = [7, 7, 8][step];
    assert.deepEqual(values(sheet), expected);
    assert.deepEqual(
      [sheet.columnCount, sheet.actualColumnCount, sheet.getRow(11).cellCount],
      [bound, populated, bound],
    );
    assert.equal(sheet.getColumnKey('dob')?.number, step === 0 ? 3 : undefined);
    if (step === 1) assert.equal(sheet.getColumn(3).width, 9);
    if (step === 2) assert.equal(sheet.findRow(6) === undefined, libraries[index] === ExcelTS);
    const bytes = await book.xlsx.writeBuffer();
    for (const reader of libraries) {
      const copy = (await new reader.Workbook().xlsx.load(bytes)).getWorksheet();
      assert.deepEqual(values(copy), expected);
      assert.deepEqual(
        [copy.columnCount, copy.actualColumnCount, copy.rowCount, copy.actualRowCount],
        [[7, 5, 6][step], populated, 11, 7],
      );
      assert.equal(copy.getColumnKey('id'), undefined);
      assert.equal(copy.getColumn(1).width, 10);
      assert.equal(copy.getColumn(2).width, 32);
      if (step === 0) {
        assert.equal(copy.getColumn(3).width, 15);
        assert.equal(copy.getColumn(3).hidden, true);
      }
      if (step < 2) {
        const grouped = copy.getColumn(step === 0 ? 5 : 3);
        assert.equal(grouped.width, 9);
        assert.equal(grouped.outlineLevel, 1);
        assert.equal(grouped.collapsed, true);
      }
    }
  }
}
console.log('Checked the Columns example through two splices and 12 XLSX transfers');

// Every nonempty pattern of seven positions, with and without replacements.
function shrink(lib, mask, start, remove, insert) {
  const sheet = new lib.Workbook().addWorksheet('Sparse');
  const row = sheet.getRow(1);
  for (let i = 0; i < 7; i++) if (mask & (1 << i)) row.getCell(i + 1).value = i + 1;
  row.splice(start, remove, ...insert);
  return {
    counts: [row.cellCount, row.actualCellCount, sheet.columnCount, sheet.actualColumnCount],
    values: row.values,
    handles: Array.from({ length: 7 }, (_, i) => row.findCell(i + 1)?.value),
  };
}
let cases = 0;
for (let mask = 1; mask < 128; mask++) {
  for (const edit of [
    [1, 2, []],
    [3, 1, []],
    [2, 3, ['x']],
    [3, 3, [4, 5]],
  ]) {
    assert.deepEqual(
      shrink(ExcelTS, mask, ...edit),
      shrink(ExcelJS, mask, ...edit),
      JSON.stringify({ mask, edit }),
    );
    cases++;
  }
}
console.log('Matched ' + cases + ' shrinking row splices');
