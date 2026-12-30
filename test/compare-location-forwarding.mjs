#!/usr/bin/env node
// Compare qualified rectangle and point location forwarding.
// Usage: node test/compare-location-forwarding.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = await import('@thegu/excelts');
const libraries = [ExcelJS, ExcelTS];

const rect = { sheetName: 'Data', top: 2, left: 3, bottom: 3, right: 4 };
const point = {
  sheetName: 'Data',
  row: 6,
  col: 7,
  address: 'G6',
  $col$row: '$G$6',
  top: 6,
  left: 7,
  bottom: 6,
  right: 7,
};
const addr = (value) => value && value.address;

async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;

  names.addEx(rect, 'RectangleName');
  assert.deepEqual(names.getNamesEx({ sheetName: 'Data', row: 2, col: 3, address: 'C2' }), [
    'RectangleName',
  ]);
  const matrix = names.getMatrix('RectangleMatrix');
  matrix.addCellEx(rect);
  assert.deepEqual(
    [
      [2, 3, 'C2'],
      [2, 4, 'D2'],
      [3, 3, 'C3'],
      [3, 4, 'D3'],
    ].map(([row, col, address]) =>
      addr(matrix.findCellEx({ sheetName: 'Data', row, col, address })),
    ),
    ['C2', 'D2', 'C3', 'D3'],
  );
  assert.equal(matrix.findSheet(rect, false).length >= 4, true);

  names.addEx(point, 'PointName');
  assert.deepEqual(names.getNamesEx(point), ['PointName']);
  const pointMatrix = names.getMatrix('PointMatrix');
  pointMatrix.addCellEx(point);
  assert.equal(pointMatrix.getCellEx(point).address, 'G6');
  assert.equal(addr(pointMatrix.findCellEx(point)), 'G6');
  assert.equal(
    pointMatrix.findSheetRow(pointMatrix.findSheet(point, false), point, false)[7].address,
    'G6',
  );
  pointMatrix.removeCellEx(point);
  assert.equal(pointMatrix.findCellEx(point), undefined);

  names.remove('Data!C2', 'RectangleName');
  assert.deepEqual(names.getNamesEx({ sheetName: 'Data', row: 2, col: 3, address: 'C2' }), [
    'RectangleMatrix',
  ]);
  names.addEx(point, 'RemoveOne');
  names.addEx(point, 'RemoveTwo');
  names.removeEx(point, 'RemoveOne');
  assert.deepEqual(names.getNamesEx(point), ['PointName', 'RemoveTwo']);
  names.removeAllNames(point);
  assert.deepEqual(names.getNamesEx(point), []);
  assert.equal(sheet.rowCount, 0);
  return book.xlsx.writeBuffer();
}

function check(book) {
  const names = book.definedNames;
  assert.deepEqual(
    names.getMatrix('RectangleName').map((cell) => cell.address),
    ['D2', 'C3', 'D3'],
  );
  assert.deepEqual(names.getNamesEx({ sheetName: 'Data', row: 2, col: 3, address: 'C2' }), [
    'RectangleMatrix',
  ]);
  assert.deepEqual(names.getNamesEx({ sheetName: 'Data', row: 6, col: 7, address: 'G6' }), []);
  assert.deepEqual(
    names.getMatrix('RectangleMatrix').map((cell) => cell.address),
    ['C2', 'D2', 'C3', 'D3'],
  );
  assert.deepEqual(
    names.getMatrix('PointMatrix').map((cell) => cell.address),
    [],
  );
}

// Keep upstream's unqualified grid and range-removal quirks separate from
// the named ranges that should survive a file transfer.
for (const Lib of libraries) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const bare = { top: 2, left: 3, bottom: 3, right: 4 };
  if (Lib === ExcelJS) {
    names.addEx(bare, 'Unqualified');
    assert.deepEqual(Object.keys(names.getMatrix('Unqualified').sheets), ['undefined']);
  } else {
    assert.throws(() => names.addEx(bare, 'Unqualified'), RangeError);
    assert.deepEqual(names.model, []);
  }
  names.addEx(rect, 'Bounds');
  names.removeEx(rect, 'Bounds');
  assert.deepEqual(names.getRanges('Bounds').ranges, Lib === ExcelJS ? ['Data!$C$2:$D$3'] : []);
}

let transfers = 0;
let secondReads = 0;
for (const Writer of libraries) {
  const bytes = await exercise(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    check(copy);
    transfers++;
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries) {
      check(await new Next.Workbook().xlsx.load(saved));
      secondReads++;
    }
  }
}
console.log(
  `Verified location forwarding across ${transfers} transfers and ${secondReads} second reads`,
);
