import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, ValueType } from '@thegu/excelts';

const address = Object.freeze({ row: '2', col: '2', address: 'B2', $col$row: '$B$2' });
const value = Object.freeze({ type: ValueType.Number, address, style: {}, value: 23, master: '' });
const comment = Object.freeze({
  texts: [{ text: 'Declared' }],
  margins: { insetmode: 'custom', inset: [new Number(0.15), 0.2, 0.3, 0.4] },
});

test('cell and row model setters accept declared addresses and comments and emit runtime records', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Records');
  let commentReads = 0;
  const record = Object.freeze({
    ...value,
    get comment() {
      commentReads++;
      return comment;
    },
  });
  sheet.getCell('B2').model = record;
  sheet.getRow(3).model = {
    number: 2,
    cells: [record, { type: 2, style: {}, value: 42, comment: { texts: [{ text: 'Plain' }] } }],
  };
  assert.equal(commentReads, 2);
  assert.equal(sheet.getCell('C3').note, 'Plain');
  const reloaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const copy of [sheet, reloaded.getWorksheet()])
    for (const ref of ['B2', 'B3']) {
      const model = copy.getCell(ref).model;
      assert.equal(model.address, ref);
      assert.equal(model.value, 23);
      assert.equal(model.comment.type, 'note');
      assert.equal(model.comment.note.texts[0].text, 'Declared');
      assert.deepEqual(model.comment.note.margins.inset, [0.15, 0.2, 0.3, 0.4]);
    }
});

test('model assignment rejects conflicting coordinates and invalid comments atomically', () => {
  const sheet = new Workbook().addWorksheet();
  const cell = sheet.getCell('B2');
  cell.value = 'Kept';
  cell.note = 'Existing';
  const before = cell.model;
  for (const invalid of [
    { address: { ...address, row: '1' } },
    { address: { ...address, col: 3 } },
    { address: { ...address, address: 'C2' } },
    { address: { ...address, $col$row: '$C$2' } },
    { address: { col: 2, row: 2 } },
    { address: [2, 2] },
    { address: { ...address, row: '02' } },
    { comment: { type: 'bogus', texts: [] } },
    { comment: { note: { texts: [] } } },
    { comment: { type: 'note' } },
    { comment: { margins: { inset: [new Number(NaN), 0, 0, 0] } } },
    { comment: { texts: [{ text: {} }] } },
  ]) {
    const input = { ...value, ...invalid };
    assert.throws(() => {
      cell.model = input;
    });
    assert.throws(() => {
      sheet.getRow(2).model = { cells: [{ ...value, address: 'A2' }, input] };
    });
    assert.equal(sheet.getCell('B2'), cell);
    assert.deepEqual(cell.model, before);
  }
});

test('declared addresses resolve shared formula origins and getters only once', () => {
  const sheet = new Workbook().addWorksheet();
  const reads = new Map();
  const point = Object.defineProperties(
    {},
    Object.fromEntries(
      Object.entries(address).map(([key, value]) => [
        key,
        {
          get() {
            reads.set(key, (reads.get(key) ?? 0) + 1);
            return value;
          },
        },
      ]),
    ),
  );
  sheet.getCell('C3').model = {
    address: point,
    type: 6,
    style: {},
    formula: 'A2+1',
    shareType: 'shared',
    range: { model: { top: 2, left: 2, bottom: 3, right: 2 } },
  };
  assert.equal(sheet.getCell('C3').formula, 'A2+1');
  assert.equal(sheet.getCell('C3').model.address, 'C3');
  assert.deepEqual([...reads.values()], [1, 1, 1, 1]);
});
