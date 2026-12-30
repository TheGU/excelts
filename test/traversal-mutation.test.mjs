import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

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

test('row and worksheet column splices change upcoming cells within the original width', () => {
  for (const bySheet of [false, true]) {
    for (const [remove, insert, expected] of [
      [
        0,
        ['b'],
        [
          [1, 'a'],
          [2, 'b'],
          [4, 'c'],
        ],
      ],
      [
        1,
        [],
        [
          [1, 'a'],
          [2, 'c'],
          [4, 'e'],
        ],
      ],
      [
        2,
        ['new', 'd'],
        [
          [1, 'a'],
          [2, 'new'],
          [3, 'd'],
          [5, 'e'],
        ],
      ],
      [4, [], [[1, 'a']]],
      [
        0,
        ['b', 'x', 'y', 'z', 'extra'],
        [
          [1, 'a'],
          [2, 'b'],
          [3, 'x'],
          [4, 'y'],
          [5, 'z'],
        ],
      ],
    ]) {
      const sheet = new Workbook().addWorksheet('Data');
      const row = sheet.addRow(['a', , 'c', , 'e']);
      const seen = [];
      row.eachCell((cell, n) => {
        assert.equal(row.findCell(n), cell);
        seen.push([n, cell.value]);
        if (n === 1) {
          if (bySheet) sheet.spliceColumns(2, remove, ...insert.map((value) => [value]));
          else row.splice(2, remove, ...insert);
        }
      });
      assert.deepEqual(seen, expected);
    }
  }
});

test('nested cell walks refresh after splicing and keep their own bounds on failure', () => {
  const row = new Workbook().addWorksheet().addRow(['a', , 'c', , 'e']);
  const outer = [],
    inner = [];
  row.eachCell((cell, n) => {
    outer.push(cell.value);
    if (n === 1) {
      row.splice(2, 0, 'b');
      assert.throws(
        () =>
          row.eachCell((current, i) => {
            inner.push(current.value);
            if (i === 2) row.splice(3, 1, 'x');
            if (i === 6) throw new Error('stop');
          }),
        /stop/,
      );
      row.getCell(5).value = 'y';
    }
  });
  assert.deepEqual(outer, ['a', 'b', 'x', 'c', 'y']);
  assert.deepEqual(inner, ['a', 'b', 'x', 'c', 'e']);
});

test('a rejected splice preserves pending cells and the original walk', () => {
  const row = new Workbook().addWorksheet().addRow(['a', , 'c', , 'e']);
  const seen = [];
  row.eachCell((cell, n) => {
    seen.push([n, cell.value]);
    if (n === 1) {
      row.getCell(2).value = 'b';
      assert.throws(() => row.splice(2, 1, 'new', { formula: true }), TypeError);
    }
  });
  assert.deepEqual(seen, [
    [1, 'a'],
    [2, 'b'],
    [3, 'c'],
    [5, 'e'],
  ]);
});

test('a spliced walk keeps its cells when a subsequent values assignment detaches them', () => {
  const row = new Workbook().addWorksheet().addRow(['a', , 'c', , 'e']);
  const seen = [];
  row.eachCell((cell, n) => {
    seen.push(cell.value);
    if (n === 1) {
      row.splice(2, 0, 'b');
      row.values = ['replacement'];
    }
  });
  assert.deepEqual(seen, ['a', 'b', 'c']);
  assert.deepEqual(row.values.slice(1), ['replacement']);
});

test('splicing a lazy merged interval refreshes upcoming followers without expanding past the old end', () => {
  for (const bySheet of [false, true]) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('A1').value = 'start';
    sheet.getCell('D1').value = 'title';
    sheet.mergeCells('D1:F1');
    const row = sheet.getRow(1);
    const seen = [];
    row.eachCell((cell, n) => {
      seen.push([n, cell.value]);
      if (n === 1) {
        if (bySheet) sheet.spliceColumns(2, 2);
        else row.splice(2, 2);
      }
    });
    assert.deepEqual(seen, [
      [1, 'start'],
      [2, 'title'],
      [3, 'title'],
      [4, 'title'],
    ]);
    assert.equal(row.findCell(5), undefined);
    assert.equal(row.findCell(6), undefined);
  }
});
