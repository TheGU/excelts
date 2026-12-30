import { storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

function mergedGrid() {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('B2:C4');
  sheet.mergeCells('F3:F6');
  sheet.getCell('A5').value = false;
  return sheet;
}

test('worksheet.eachRow visits blank merged extents in sparse row order once', () => {
  const sheet = mergedGrid();
  const seen = [];
  sheet.eachRow((row, number) => {
    const cells = [];
    row.eachCell((cell) => cells.push(cell.address));
    seen.push([number, row.number, cells]);
  });
  assert.deepEqual(seen, [
    [2, 2, ['C2']],
    [3, 3, ['B3', 'C3']],
    [4, 4, ['B4', 'C4', 'F4']],
    [5, 5, ['A5', 'F5']],
    [6, 6, ['F6']],
  ]);
});

test('row.eachCell visits blank merge followers in column order', () => {
  const sheet = mergedGrid();
  const seen = [];
  sheet.getRow(3).eachCell((cell, column) => seen.push([cell.address, column]));
  assert.deepEqual(seen, [
    ['B3', 2],
    ['C3', 3],
  ]);
});

test('merged projections keep live cell identity and writes through followers', () => {
  const sheet = mergedGrid();
  const accessed = sheet.getCell('C3');
  const seen = [];
  sheet.getRow(3).eachCell((cell) => seen.push(cell));
  assert.equal(seen[1], accessed);
  const follower = seen[0];
  assert.equal(follower.address, 'B3');
  follower.value = 'through';
  assert.equal(sheet.getCell('B2').value, 'through');
  assert.equal(sheet.getCell('B3'), follower);
});

test('column.eachCell includeEmpty spans merged rows and sparse gaps', () => {
  const sheet = mergedGrid();
  const merged = [];
  sheet.getColumn(6).eachCell((cell, row) => merged.push([cell.address, row]));
  assert.deepEqual(merged, [
    ['F2', 2],
    ['F3', 3],
    ['F4', 4],
    ['F5', 5],
    ['F6', 6],
  ]);
  const seen = [];
  sheet
    .getColumn(7)
    .eachCell({ includeEmpty: true }, (cell, row) => seen.push([cell.address, row]));
  assert.deepEqual(seen, [
    ['G1', 1],
    ['G2', 2],
    ['G3', 3],
    ['G4', 4],
    ['G5', 5],
    ['G6', 6],
  ]);
});

test('merging during a cell walk adds only followers inside the original width', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.addRow(['start', , , , 'last']);
  const seen = [];
  row.eachCell((cell, n) => {
    seen.push([n, cell.master.address]);
    if (n === 1) {
      sheet.mergeCells('B1:D1');
      sheet.mergeCells('F1:XFD1');
    }
  });
  assert.deepEqual(seen, [
    [1, 'A1'],
    [3, 'B1'],
    [4, 'B1'],
    [5, 'E1'],
  ]);
  assert.equal(row.storedCell(7), undefined);
  assert.equal(row.storedCell(16384), undefined);
});

test('worksheet and column walks pick up new vertical merges and drop stale rows after a splice', () => {
  for (const column of [false, true]) {
    for (const move of [false, true]) {
      const sheet = new Workbook().addWorksheet();
      sheet.getCell('B1').value = 'start';
      if (move) {
        sheet.getCell('B4').value = 'title';
        sheet.mergeCells('B4:B6');
      } else sheet.getCell('B5').value = 'end';
      const seen = [];
      const visit = (_, n) => {
        seen.push(n);
        if (n === 1) {
          if (move) sheet.spliceRows(2, 2);
          else sheet.mergeCells('B2:B4');
        }
      };
      if (column) sheet.getColumn(2).eachCell(visit);
      else sheet.eachRow(visit);
      assert.deepEqual(seen, move ? [1, 2, 3, 4] : [1, 3, 4, 5]);
      assert.equal(sheet.rowCount, move ? 4 : 5);
      assert.equal(sheet.findRow(6), undefined);
    }
  }
});

test('nested walks detect replacement merges with the same count even after an exception', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.addRow(['start', , , , , , 'last']);
  sheet.mergeCells('B1:C1');
  const seen = [];
  row.eachCell((cell, n) => {
    seen.push(n);
    if (n === 1) {
      assert.throws(
        () =>
          row.eachCell((_, index) => {
            if (index === 1) {
              sheet.unMergeCells('B1:C1');
              sheet.mergeCells('D1:F1');
            }
            if (index === 5) throw new Error('stop');
          }),
        /stop/,
      );
    }
  });
  assert.deepEqual(seen, [1, 5, 6, 7]);
  assert.equal(
    row.allocatedCells().some((cell) => cell.col === 3),
    false,
  );
  assert.equal(row.findCell(3).value, null);
  assert.equal(row.findCell(3).isMerged, false);
});

test('a merge in a replacement row does not attach its followers to a detached walk', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.addRow(['start', , , , 'last']);
  const seen = [];
  row.eachCell((cell, n) => {
    seen.push(cell.address);
    if (n === 1) {
      row.values = ['new'];
      sheet.mergeCells('B1:D1');
    }
  });
  assert.deepEqual(seen, ['A1', 'E1']);
  assert.equal(row.storedCell(3), undefined);
  assert.equal(row.findCell(3).master.address, 'B1');
});

test('new merges recheck the follower limit before another callback or gap allocation', () => {
  for (const includeEmpty of [true, false]) {
    for (const column of [true, false]) {
      const sheet = new Workbook().addWorksheet();
      sheet.getCell('A1').value = 'start';
      sheet.getCell('A10').value = 'last';
      const seen = [];
      const visit = (_, n) => {
        seen.push(n);
        if (n === 1) sheet.mergeCells('B1:XFD1048576');
      };
      const options = { includeEmpty, maxMergedCells: 8 };
      assert.throws(() => {
        if (column) sheet.getColumn(1).eachCell(options, visit);
        else sheet.eachRow(options, visit);
      }, /merged cell limit/i);
      assert.deepEqual(seen, [1]);
      assert.equal(storedRow(sheet, 2), undefined);
      assert.equal(storedRow(sheet, 1048576), undefined);
    }
  }
});

test('a merge reaching the exact limit may extend past the initial last row', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'start';
  sheet.getCell('A4').value = 'last';
  const seen = [];
  sheet.eachRow({ maxMergedCells: 5 }, (_, n) => {
    seen.push(n);
    if (n === 1) sheet.mergeCells('B1:B6');
  });
  assert.deepEqual(seen, [1, 2, 3, 4]);
  assert.equal(storedRow(sheet, 5), undefined);
});
