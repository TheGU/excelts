import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

test('invalid array cells cannot publish a partial worksheet append or insert', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Input');
  sheet.columns = [{ key: 'sku' }, { key: 'qty' }];
  const existing = sheet.addRow(['keep', 7]);
  const total = sheet.getCell('B1');
  total.font = { italic: true };
  book.definedNames.add('Input!B1', 'Qty');
  const invalid = JSON.parse('["bad",{"formula":{}}]');
  const batch = [['first', 0], invalid];
  const before = book.model;
  for (const edit of [
    () => sheet.addRow(invalid),
    () => sheet.insertRow(1, invalid),
    () => sheet.addRows(batch, 'i+'),
    () => sheet.insertRows(1, batch, 'o+'),
    () => sheet.addRows([{ sku: 'first' }, { qty: invalid[1] }]),
    () => sheet.insertRows(1, [{ sku: 'first' }, { qty: invalid[1] }]),
  ]) {
    assert.throws(edit, TypeError);
    assert.equal(sheet.getRow(1), existing);
    assert.equal(existing.getCell('qty'), total);
    assert.deepEqual(book.model, before);
  }
  const next = sheet.addRow({ sku: 'next', qty: 0 });
  assert.equal(next.number, 2);
  assert.equal(next.getCell('qty').value, 0);
});

test('mixed batches read matching keys once and roll back a late invalid record', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Input');
  sheet.columns = [{ key: 'qty' }, { key: 'sku' }, { key: 'active' }];
  const original = sheet.addRow(['tail']);
  let reads = 0;
  const data = {
    sku: 'mapped',
    get qty() {
      reads++;
      return 0;
    },
    active: false,
    get ignored() {
      throw new Error('Read an unconfigured key');
    },
  };
  const invalid = JSON.parse('{"sku":"bad","qty":{"formula":{}}}');
  const mixed = [data, [2, 'positional'], invalid];
  for (const apply of [() => sheet.addRows(mixed), () => sheet.insertRows(1, mixed)]) {
    reads = 0;
    assert.throws(apply, TypeError);
    assert.equal(reads, 1);
    assert.equal(sheet.rowCount, 1);
    assert.equal(sheet.getRow(1), original);
    assert.equal(sheet.getCell('A1').value, 'tail');
  }
  reads = 0;
  const rows = sheet.insertRows(1, [data, [2, 'positional']]);
  assert.equal(reads, 1);
  assert.deepEqual(rows[0].values.slice(1), [0, 'mapped', false]);
  assert.deepEqual(rows[1].values.slice(1), [2, 'positional']);
  assert.equal(sheet.getCell('A3').value, 'tail');
});

test('table input validates row shapes and all values before publishing edits', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Input');
  sheet.getCell('A1').value = 'keep';
  const options = {
    name: 'Items',
    ref: 'A1',
    columns: [{ name: 'Key' }, { name: 'When' }],
  };
  const invalid = JSON.parse('["bad",{"formula":{}}]');
  const fakeRow = { slice: () => ['wrong'] };
  for (const bad of [invalid, fakeRow, null, 'text']) {
    assert.throws(() => sheet.addTable({ ...options, rows: [['first'], bad] }), TypeError);
    assert.equal(sheet.getTable('Items'), undefined);
    assert.equal(sheet.getCell('A1').value, 'keep');
    assert.equal(sheet.findCell('A2'), undefined);
  }
  const stamp = new Date('2021-03-12T00:00:00Z');
  const table = sheet.addTable({ ...options, rows: [['first', stamp], ['second']] });
  const draft = table.model;
  const before = structuredClone(draft);
  for (const edit of [
    () => table.addRow(invalid, 0),
    () => table.addColumn({ name: 'Extra' }, invalid, 1),
    () => {
      table.model = { ...options, rows: [fakeRow] };
    },
  ]) {
    assert.throws(edit, TypeError);
    assert.equal(table.model, draft);
    assert.deepEqual(structuredClone(table.model), before);
  }
  table.addRow(['third', stamp]);
  table.addColumn({ name: 'Extra' }, [stamp, , false], 1);
  stamp.setUTCFullYear(2030);
  table.commit();
  for (const ref of ['B2', 'C2', 'C4'])
    assert.equal(sheet.getCell(ref).value.getUTCFullYear(), 2021);
  assert.equal(sheet.getCell('B3').value, null);
  assert.equal(sheet.getCell('B4').value, false);
});
