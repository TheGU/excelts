import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelTS, { Workbook } from 'excelts';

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
  assert.equal(sheet.findRow(11), undefined);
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
