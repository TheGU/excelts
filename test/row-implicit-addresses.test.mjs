import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, ValueType } from '@thegu/excelts';

const value = (address, number) => ({ address, type: ValueType.Number, value: number, style: {} });
test('row assignment resolves consecutive omitted addresses without changing frozen inputs', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data'),
    row = sheet.getRow(3);
  const shared = { font: { bold: true } };
  let reads = 0;
  const implicit = Object.freeze({
    get address() {
      reads++;
      return undefined;
    },
    type: ValueType.Number,
    value: 2,
    style: shared,
  });
  const cells = Object.freeze([
    value('B3', 1),
    implicit,
    {
      type: ValueType.Formula,
      formula: 'B3+C3',
      result: 3,
      style: shared,
      comment: { type: 'note', note: { texts: [{ text: 'Total' }] } },
    },
    value('G3', 4),
    value(null, 5),
    value('', 6),
  ]);
  row.model = { number: 3, cells };
  assert.equal(reads, 1);
  assert.equal(row.getCell(3).style, row.getCell(4).style);
  assert.equal(row.getCell(4).note, 'Total');
  assert.deepEqual(
    row.model.cells.map((c) => c.address),
    ['B3', 'C3', 'D3', 'G3', 'H3', 'I3'],
  );
  const restored = new Workbook();
  restored.model = book.model;
  for (const other of [restored, await new Workbook().xlsx.load(await book.xlsx.writeBuffer())]) {
    const copy = other.getWorksheet(1).getRow(3);
    assert.equal(copy.getCell(3).value, 2);
    assert.equal(copy.getCell(4).formula, 'B3+C3');
    assert.equal(copy.getCell(4).result, 3);
    assert.equal(copy.getCell(4).font.bold, true);
    assert.equal(copy.getCell(4).note, 'Total');
    assert.equal(copy.getCell(9).value, 6);
  }
});

test('a missing or conflicting model coordinate fails before any row edits', () => {
  const row = new Workbook().addWorksheet().addRow(['keep']);
  const before = row.model;
  const implicit = value(undefined, 12);
  for (const cells of [
    [implicit],
    [value('XFD1', 1), implicit],
    [value('B1', 1), value('A1', 2), implicit],
    [value('B1', 1), { type: ValueType.Merge, address: 'C1', master: 'B1', style: {} }, implicit],
    [value('A1', 1), value('C2', 2)],
    [value('A1', 1), value(0, 2)],
    [value('A1', 1), { type: ValueType.Merge, master: 'A1', style: {} }],
  ]) {
    assert.throws(() => {
      row.model = { height: 20, cells };
    });
    assert.deepEqual(row.model, before);
  }
  assert.throws(() => {
    row.getCell(1).model = implicit;
  });
  assert.deepEqual(row.model, before);
});

test('row models use the source row for inferred shared formula bounds', () => {
  const row = new Workbook().addWorksheet().getRow(5);
  const start = {
    type: ValueType.Formula,
    style: {},
    shareType: 'shared',
    formula: 'A3+1',
    range: { model: { top: 3, left: 2, bottom: 4, right: 2 } },
  };
  row.model = { number: 3, cells: [value('A3', 1), start] };
  assert.equal(row.getCell(2).formula, 'A3+1');
  assert.equal(row.model.cells[1].address, 'B5');
  start.range.model.left = 1;
  assert.throws(() => {
    row.model = { number: 3, cells: [value('A3', 4), start] };
  }, /top left/);
  assert.equal(row.getCell(1).value, 1);
});
