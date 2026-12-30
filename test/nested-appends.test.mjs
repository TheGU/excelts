import { storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelTS, { Workbook } from '@thegu/excelts';

function data(book = new Workbook()) {
  const sheet = book.addWorksheet('Data');
  sheet.columns = [{ key: 'label' }];
  return sheet;
}

function records(sheet) {
  const result = [];
  sheet.eachRow((row, n) => result.push([n, row.getCell(1).value]));
  return result;
}

test('nested appends reserve distinct positions at each depth and resume after the last write', () => {
  const sheet = data();
  const batch = sheet.addRows([
    ['first'],
    {
      get label() {
        const middle = sheet.addRow({
          get label() {
            assert.equal(sheet.addRow(['inner']).number, 4);
            return 'middle';
          },
        });
        assert.equal(middle.number, 3);
        return 'outer';
      },
    },
    ,
    ['last'],
  ]);
  assert.deepEqual(
    batch.map((row) => row.number),
    [1, 2, 5],
  );
  assert.deepEqual(records(sheet), [
    [1, 'first'],
    [2, 'outer'],
    [3, 'middle'],
    [4, 'inner'],
    [5, 'last'],
  ]);
  assert.equal(sheet.rowCount, 5);
  assert.equal(sheet.lastRow, batch[2]);
});

test('a distant row created by a getter remains the last row until the next append', () => {
  const sheet = data();
  const values = [];
  Object.defineProperty(values, 0, {
    get() {
      sheet.getCell('A5').value = 'distant';
      return 'outer';
    },
  });
  const row = sheet.addRow(values);
  assert.equal(row.number, 1);
  assert.equal(sheet.rowCount, 5);
  assert.equal(sheet.lastRow.getCell(1).value, 'distant');
  assert.equal(sheet.addRow(['after']).number, 6);
  assert.deepEqual(records(sheet), [
    [1, 'outer'],
    [5, 'distant'],
    [6, 'after'],
  ]);
});

test('an outer batch failure discards only its staged rows and releases reservations', () => {
  const sheet = data();
  assert.throws(() =>
    sheet.addRows([
      ['pending'],
      {
        get label() {
          sheet.addRow(['completed']);
          return 'outer';
        },
      },
      [Infinity],
    ]),
  );
  assert.deepEqual(records(sheet), [[3, 'completed']]);
  assert.equal(sheet.findRow(1), undefined);
  assert.equal(sheet.findRow(2), undefined);
  assert.throws(
    () =>
      sheet.addRow({
        get label() {
          throw new Error('stop');
        },
      }),
    /stop/,
  );
  assert.equal(sheet.addRow(['next']).number, 4);
});

test('replacing the model during an append leaves the old handle detached and restarts positions', () => {
  const sheet = data();
  const other = data();
  other.addRow(['replacement']);
  const batch = sheet.addRows([
    ['pending'],
    {
      get label() {
        sheet.model = other.model;
        return 'old';
      },
    },
    ['new'],
  ]);
  assert.equal(batch[1].getCell(1).value, 'old');
  assert.notEqual(sheet.getRow(1), batch[0]);
  assert.equal(sheet.getRow(2), batch[2]);
  assert.deepEqual(records(sheet), [
    [1, 'replacement'],
    [2, 'new'],
  ]);
  assert.equal(sheet.addRow(['next']).number, 3);
});

test('inherited styles follow the row immediately above each interleaved append', () => {
  const sheet = data();
  sheet.addRow(['top']).getCell(1).numFmt = '0.00';
  const batch = sheet.addRows(
    [
      {
        get label() {
          sheet.addRow(['inserted']).getCell(1).numFmt = '0%';
          return 'outer';
        },
      },
      ['after'],
    ],
    'i',
  );
  assert.equal(batch[0].getCell(1).numFmt, '0.00');
  assert.equal(batch[1].getCell(1).numFmt, '0%');
  assert.deepEqual(records(sheet), [
    [1, 'top'],
    [2, 'outer'],
    [3, 'inserted'],
    [4, 'after'],
  ]);
});

test('a getter cannot overwrite an explicit write to the pending coordinate', () => {
  const sheet = data();
  assert.throws(
    () =>
      sheet.addRow({
        get label() {
          sheet.getCell('A1').value = 'explicit';
          return 'outer';
        },
      }),
    /occupied|conflict/i,
  );
  assert.deepEqual(records(sheet), [[1, 'explicit']]);
  assert.equal(sheet.addRow(['after']).number, 2);
});

test('a nested overflow cannot publish a partial batch or lose the last valid row', () => {
  const sheet = data();
  sheet.getCell('A1048575').value = 'penultimate';
  assert.throws(
    () =>
      sheet.addRow({
        get label() {
          sheet.addRow(['past the end']);
          return 'outer';
        },
      }),
    RangeError,
  );
  assert.equal(sheet.rowCount, 1048575);
  assert.equal(sheet.addRow(['last']).number, 1048576);
});

test('a streaming commit inside a getter prevents later publication into released rows', async () => {
  const writer = new ExcelTS.stream.xlsx.WorkbookWriter();
  const sheet = data(writer);
  assert.throws(
    () =>
      sheet.addRow({
        get label() {
          sheet.addRow(['committed']).commit();
          return 'outer';
        },
      }),
    /committed/i,
  );
  assert.equal(sheet.findRow(1), undefined);
  assert.equal(sheet.addRow(['after']).number, 3);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual(records(copy.getWorksheet('Data')), [
    [2, 'committed'],
    [3, 'after'],
  ]);
});

test('a merge created over a pending row cannot redirect staged values to its master', () => {
  const sheet = data();
  sheet.getColumn(2).key = 'amount';
  sheet.addRow(['source', 'original']);
  assert.throws(
    () =>
      sheet.addRow({
        get label() {
          sheet.mergeCells('B1:B2');
          return 'outer';
        },
        amount: 'changed',
      }),
    /occupied|conflict/i,
  );
  assert.equal(sheet.getCell('B1').value, 'original');
  assert.equal(storedRow(sheet, 2), undefined);
  assert.equal(sheet.getCell('B2').master.address, 'B1');
  assert.equal(sheet.addRow(['next']).number, 3);
});
