import { storedRow } from './sparse-handles.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelTS, { Workbook } from '@thegu/excelts';

function data(book = new Workbook()) {
  const sheet = book.addWorksheet('Data');
  sheet.columns = [{ key: 'label' }];
  sheet.addRows([['top'], ['bottom']]);
  return sheet;
}

function records(sheet) {
  const rows = [];
  sheet.eachRow((row, n) => rows.push([n, row.getCell(1).value]));
  return rows;
}

function input(action) {
  return {
    get label() {
      action();
      return 'new';
    },
  };
}

test('insertions and replacements preserve nested row numbers, handles and values', () => {
  for (const op of ['insertRow', 'insertRows', 'spliceRows', 'replace']) {
    const sheet = data();
    let inner;
    const item = input(() => {
      inner = sheet.addRow(['inner']);
      assert.equal(sheet.findRow(inner.number), inner);
    });
    if (op === 'insertRow') sheet.insertRow(2, item);
    else if (op === 'insertRows') sheet.insertRows(2, [item, ['second']]);
    else sheet.spliceRows(2, op === 'replace' ? 1 : 0, item);
    const expected = ['top', 'new'];
    if (op === 'insertRows') expected.push('second');
    if (op !== 'replace') expected.push('bottom');
    expected.push('inner');
    assert.deepEqual(
      records(sheet),
      expected.map((value, i) => [i + 1, value]),
    );
    assert.equal(inner, sheet.lastRow);
    assert.equal(sheet.addRow(['next']).number, expected.length + 1);
  }
});

test('shrinking a sparse tail appends after its new position, never after a deleted value', () => {
  const sheet = data();
  sheet.getCell('A8').value = 'end';
  let inner;
  sheet.spliceRows(
    2,
    3,
    input(() => {
      inner = sheet.addRow(['inner']);
    }),
  );
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'new'],
    [6, 'end'],
    [7, 'inner'],
  ]);
  assert.equal(sheet.lastRow, inner);
  sheet.spliceRows(
    6,
    2,
    input(() => {
      inner = sheet.addRow(['again']);
    }),
  );
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'new'],
    [6, 'new'],
    [7, 'again'],
  ]);
  assert.equal(inner, sheet.getRow(7));
});

test('nested batches follow a shifted lazy merge and keep names and original styles', async () => {
  const sheet = data();
  sheet.getCell('A2').numFmt = '0.00';
  sheet.getCell('A2').name = 'Heading';
  sheet.mergeCells('A2:B10');
  let nested;
  const added = sheet.insertRows(
    2,
    [
      input(() => {
        nested = sheet.addRows([['one'], ['two']]);
      }),
      input(() => sheet.addRow(['three'])),
    ],
    'o+',
  );
  assert.equal(added[0].getCell(1).numFmt, '0.00');
  assert.deepEqual(
    nested.map((row) => row.number),
    [13, 14],
  );
  assert.equal(sheet.getRow(13), nested[0]);
  assert.equal(sheet.getCell('A15').value, 'three');
  assert.equal(storedRow(sheet, 11), undefined);
  assert.equal(sheet.getCell('B12').master.address, 'A4');
  assert.deepEqual(sheet.workbook.definedNames.getRanges('Heading').ranges, ['Data!$A$4']);
  const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('B12').master.address, 'A4');
  assert.equal(copy.getWorksheet().getCell('A15').value, 'three');
});

test('nested appends after a shrinking edit can reuse a vacated coordinate and inherit a shifted style', () => {
  const sheet = data();
  sheet.addRows([['third'], ['last']]);
  sheet.getCell('A4').numFmt = '0%';
  let inner;
  sheet.spliceRows(
    2,
    2,
    input(() => {
      inner = sheet.addRow([5], 'i');
    }),
  );
  assert.equal(sheet.lastRow, inner);
  assert.equal(inner.number, 4);
  assert.equal(inner.getCell(1).numFmt, '0%');
  assert.equal(sheet.getCell('A3').value, 'last');
});

test('failed growth keeps an independent completed append without shifting original cells', () => {
  const sheet = data();
  const bottom = sheet.getRow(2);
  let inner;
  assert.throws(() =>
    sheet.insertRows(2, [
      input(() => {
        inner = sheet.addRow(['saved']);
      }),
      [Infinity],
    ]),
  );
  assert.equal(sheet.getRow(2), bottom);
  assert.equal(inner.number, 5);
  assert.equal(sheet.findRow(5), inner);
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'bottom'],
    [5, 'saved'],
  ]);
  assert.equal(sheet.addRow(['after']).number, 6);
});

test('a model assigned by an insertion getter is never overwritten by pending rows', () => {
  const sheet = data();
  const other = data();
  other.getCell('A2').value = 'replacement';
  sheet.insertRow(
    2,
    input(() => {
      sheet.model = other.model;
      sheet.addRow(['inside']);
    }),
  );
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'replacement'],
    [3, 'inside'],
  ]);
  assert.equal(sheet.addRow(['after']).number, 4);
});

test('inserting up to the final worksheet row rejects a nested overflow before publishing', () => {
  const sheet = data();
  sheet.mergeCells('A2:A1048575');
  assert.throws(
    () =>
      sheet.insertRow(
        2,
        input(() => sheet.addRow(['overflow'])),
      ),
    RangeError,
  );
  assert.equal(sheet.rowCount, 1048575);
  assert.equal(sheet.findRow(1048576), undefined);
  assert.equal(sheet.addRow(['last']).number, 1048576);
});

test('nested appends survive an insertion before the first streaming commit', async () => {
  const book = new ExcelTS.stream.xlsx.WorkbookWriter();
  const sheet = data(book);
  sheet.insertRow(
    2,
    input(() => sheet.addRow(['inner'])),
  );
  await book.commit();
  const copy = await new Workbook().xlsx.load(book.stream.read());
  assert.deepEqual(records(copy.getWorksheet('Data')), [
    [1, 'top'],
    [2, 'new'],
    [3, 'bottom'],
    [4, 'inner'],
  ]);
});

test('a distant write during input evaluation survives and places the next append after it', () => {
  const sheet = data();
  sheet.insertRow(
    2,
    input(() => {
      sheet.getCell('A10').value = 'far';
      sheet.addRow(['next']);
    }),
  );
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'new'],
    [3, 'bottom'],
    [10, 'far'],
    [11, 'next'],
  ]);
  assert.equal(sheet.findRow(9), undefined);
});

test('failed shrink restores occupied positions and keeps writes beyond the old end', () => {
  const sheet = data();
  sheet.addRows([['third'], ['last']]);
  const original = sheet.lastRow;
  let later;
  assert.throws(
    () =>
      sheet.spliceRows(
        2,
        2,
        input(() => {
          const batch = sheet.addRows([['needs space'], ['independent']]);
          later = batch[1];
          throw new Error('stop');
        }),
      ),
    /stop/,
  );
  assert.equal(sheet.getRow(4), original);
  assert.equal(sheet.getRow(5), later);
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'bottom'],
    [3, 'third'],
    [4, 'last'],
    [5, 'independent'],
  ]);
});

test('a streaming commit cannot flush a partially evaluated insertion', async () => {
  const book = new ExcelTS.stream.xlsx.WorkbookWriter();
  const sheet = data(book);
  sheet.insertRow(
    2,
    input(() => {
      const inner = sheet.addRow(['inner']);
      assert.throws(() => inner.commit(), /inserted rows/i);
      assert.throws(() => sheet.commit(), /inserted rows/i);
    }),
  );
  sheet.getRow(4).commit();
  await book.commit();
  const copy = await new Workbook().xlsx.load(book.stream.read());
  assert.deepEqual(records(copy.getWorksheet('Data')), [
    [1, 'top'],
    [2, 'new'],
    [3, 'bottom'],
    [4, 'inner'],
  ]);
});

test('changing the source array during insertion cannot displace a name past its shifted row', () => {
  const sheet = data();
  sheet.getCell('A2').name = 'BottomValue';
  const values = [
    input(() => {
      values.push(['extra']);
      sheet.addRow(['nested']);
    }),
  ];
  sheet.insertRows(2, values);
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'new'],
    [3, 'bottom'],
    [4, 'nested'],
  ]);
  assert.deepEqual(sheet.workbook.definedNames.getRanges('BottomValue').ranges, ['Data!$A$3']);
});

test('a later inserted row reads the earlier input and keeps its live row and cell handles', () => {
  for (const read of [
    (sheet) => sheet.getRow(2).getCell(1),
    (sheet) => sheet.findRow(2)?.findCell(1),
    (sheet) => sheet.getCell('A2'),
    (sheet) => sheet.findCell('A2'),
  ]) {
    const sheet = data();
    let cell, first;
    const rows = sheet.insertRows(2, [
      ['first'],
      {
        get label() {
          cell = read(sheet);
          first = sheet.findRow(2);
          return cell.value + ' second';
        },
      },
    ]);
    assert.equal(rows[1].getCell(1).value, 'first second');
    assert.equal(first, rows[0]);
    assert.equal(cell, rows[0].getCell(1));
    assert.equal(sheet.getCell('A4').value, 'bottom');
  }
});

test('later columns in an input see the current row as it is populated', () => {
  const sheet = data();
  sheet.columns = [{ key: 'label' }, { key: 'copy' }];
  let row, cell;
  const added = sheet.insertRow(2, {
    label: 'first',
    get copy() {
      row = sheet.getRow(2);
      cell = row.getCell(1);
      return cell.value + ' second';
    },
  });
  assert.equal(added.getCell(2).value, 'first second');
  assert.equal(row, added);
  assert.equal(cell, added.getCell(1));
});

test('row metrics and shifted handles follow the edit when queried before any point reads', () => {
  for (const [remove, count, tail] of [
    [0, 7, 'bottom'],
    [2, 5, 'fourth'],
    [3, 4, 'fifth'],
  ]) {
    const sheet = data();
    sheet.addRows([['third'], ['fourth'], ['fifth']]);
    let shifted, current;
    sheet.spliceRows(
      2,
      remove,
      ['first'],
      input(() => {
        assert.equal(sheet.rowCount, count);
        assert.equal(sheet.actualRowCount, count - 1);
        assert.equal(sheet.lastRow.getCell(1).value, 'fifth');
        shifted = sheet.getRow(4);
        current = sheet.findRow(3);
        assert.equal(shifted.getCell(1).value, tail);
        assert.deepEqual(
          sheet.findRows(2, 3).map((row) => row.number),
          [2, 3, 4],
        );
        assert.equal(sheet.getSheetValues()[2][1], 'first');
        assert.equal(records(sheet).length, count - 1);
      }),
    );
    assert.equal(sheet.findRow(3), current);
    assert.equal(sheet.findRow(4), shifted);
  }
});

test('a getter retains handles allocated in gaps and in a shifted lazy merge', () => {
  const sheet = data();
  sheet.mergeCells('A2:B100000');
  let follower;
  sheet.insertRows(2, [
    ['first'],
    input(() => {
      assert.equal(sheet.findCell('A2').value, 'first');
      assert.equal(sheet.rowCount, 100002);
      follower = sheet.getCell('B90000');
      assert.equal(follower.master.address, 'A4');
      assert.equal(follower.value, 'bottom');
    }),
  ]);
  assert.equal(sheet.findCell('B90000'), follower);
  assert.equal(storedRow(sheet, 89999), undefined);
  assert.equal(storedRow(sheet, 90001), undefined);
  const sparse = data();
  sparse.getCell('A20').value = 'end';
  let blank;
  sparse.insertRows(2, [
    ['first'],
    input(() => {
      blank = sparse.getRow(12);
      blank.getCell(1).value = 'middle';
    }),
  ]);
  assert.equal(sparse.findRow(12), blank);
  assert.equal(sparse.getCell('A22').value, 'end');
});

test('a rejected insertion leaves the original grid intact after reading shifted rows', () => {
  const sheet = data();
  const original = sheet.getRow(2);
  let staged;
  assert.throws(
    () =>
      sheet.insertRows(2, [
        ['first'],
        input(() => {
          staged = sheet.getRow(2);
          sheet.getCell('A4').value = 'changed';
          throw new Error('reject input');
        }),
      ]),
    /reject input/,
  );
  assert.notEqual(staged, original);
  assert.equal(sheet.getRow(2), original);
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'bottom'],
  ]);
  assert.equal(sheet.addRow(['after']).number, 3);
});

test('model replacement after a staged read detaches the whole insertion', () => {
  const sheet = data();
  const replacement = data();
  replacement.getCell('A2').value = 'replacement';
  sheet.insertRows(2, [
    ['first'],
    input(() => {
      assert.equal(sheet.getCell('A2').value, 'first');
      sheet.model = replacement.model;
      assert.equal(sheet.getCell('A2').value, 'replacement');
    }),
  ]);
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'replacement'],
  ]);
});

test('insertion beyond the tail exposes only rows reached so far while reserving later positions', () => {
  const sheet = data();
  const counts = [];
  const capture = input(() => counts.push([sheet.rowCount, sheet.lastRow?.number]));
  sheet.insertRows(7, [capture, capture, capture]);
  assert.deepEqual(counts, [
    [7, 7],
    [8, 8],
    [9, 9],
  ]);
  assert.equal(sheet.findRow(6), undefined);
  let inner;
  sheet.insertRows(10, [
    input(() => {
      inner = sheet.addRow(['inner']);
    }),
    ['second'],
  ]);
  assert.equal(inner.number, 12);
  assert.equal(sheet.lastRow, inner);
  assert.equal(sheet.getCell('A11').value, 'second');
  assert.equal(sheet.addRow(['after']).number, 13);
});

test('a row created before the insertion point stays attached after a sparse lookup', () => {
  const sheet = data();
  let prefix;
  sheet.insertRows(8, [
    input(() => {
      prefix = sheet.getRow(5);
      prefix.getCell(1).value = 'prefix';
    }),
  ]);
  assert.equal(sheet.findRow(5), prefix);
  assert.equal(sheet.getCell('A5').value, 'prefix');
  assert.equal(sheet.getCell('A8').value, 'new');
});

test('reading a shifted merge follower cannot extend the original sheet on rollback', () => {
  const sheet = data();
  sheet.mergeCells('A2:B10');
  assert.throws(
    () =>
      sheet.insertRows(2, [
        ['first'],
        input(() => {
          assert.equal(sheet.getCell('B12').master.address, 'A4');
          throw new Error('stop');
        }),
      ]),
    /stop/,
  );
  assert.equal(sheet.rowCount, 10);
  assert.equal(sheet.findRow(12), undefined);
  assert.equal(sheet.getCell('B10').master.address, 'A2');
});
