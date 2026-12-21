import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

test('eachCell visits newly populated positions inside the original bounds', () => {
  const sheet = new Workbook().addWorksheet();
  for (const address of ['A1', 'D1', 'A5']) sheet.getCell(address).value = address;

  const seen = [];
  sheet.eachRow((row) => {
    row.eachCell((cell) => {
      seen.push(cell.address);
      if (cell.address === 'A1') {
        for (const address of ['C1', 'H1', 'C4', 'A6']) {
          sheet.getCell(address).value = address;
        }
      }
    });
  });

  assert.deepEqual(seen, ['A1', 'C1', 'D1', 'C4', 'A5']);
});

test('eachRow skips a future row whose value is cleared during traversal', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'first';
  sheet.getCell('A3').value = 'to clear';
  sheet.getCell('A5').value = 'last';

  const seen = [];
  sheet.eachRow((row) => {
    seen.push(row.number);
    if (row.number === 1) sheet.getCell('A3').value = null;
  });

  assert.deepEqual(seen, [1, 5]);
});

test('nested eachRow traversal sees the live rows independently', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'first';
  sheet.getCell('A3').value = 'third';

  const outer = [];
  const inner = [];
  sheet.eachRow((row) => {
    outer.push(row.number);
    if (row.number === 1) sheet.eachRow((nested) => inner.push(nested.number));
  });

  assert.deepEqual(outer, [1, 3]);
  assert.deepEqual(inner, [1, 3]);
});

test('eachRow and eachCell do not visit appended entries beyond their bounds', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'one';
  sheet.getCell('A2').value = 'two';
  const rows = [];
  sheet.eachRow((row) => {
    rows.push(row.number);
    if (row.number === 1) sheet.getCell('A4').value = 'later row';
  });

  const cells = [];
  sheet.getRow(1).eachCell((cell) => {
    cells.push(cell.address);
    if (cell.address === 'A1') sheet.getCell('F1').value = 'later cell';
  });

  assert.deepEqual(rows, [1, 2]);
  assert.deepEqual(cells, ['A1']);
});

test('nested callback failures restore the outer walk and skip deleted additions', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 1;
  sheet.getCell('A8').value = 8;
  const visited = [];
  sheet.eachRow((r, n) => {
    visited.push(n);
    if (n === 1) {
      assert.throws(
        () =>
          sheet.eachRow(() => {
            sheet.getCell('A6').value = 6;
            throw new Error('inner');
          }),
        /inner/,
      );
      sheet.getCell('A3').value = 3;
      sheet.getCell('A5').value = 5;
      sheet.getRow(5).destroy();
    }
    if (n === 3) {
      sheet.getCell('A2').value = 2;
      sheet.getCell('A4').value = 4;
    }
  });
  assert.deepEqual(visited, [1, 3, 4, 6, 8]);
  assert.equal(sheet.findRow(5), undefined);
});

test('replacing row values leaves the active walk on the original handles', () => {
  const row = new Workbook().addWorksheet().addRow([1, , 3]);
  const third = row.getCell(3);
  const seen = [];
  row.eachCell((cell, n) => {
    seen.push(cell);
    if (n === 1) row.values = ['new', 'next'];
  });
  assert.equal(seen.length, 2);
  assert.equal(seen[1], third);
  assert.equal(row.findCell(3), undefined);
  assert.equal(row.getCell(2).value, 'next');
});
