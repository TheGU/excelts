import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { Workbook } from '@thegu/excelts';

function makeCell() {
  const book = new Workbook();
  const cell = book.addWorksheet('Notes').getCell(1, 1);
  cell.value = 1;
  return { book, cell };
}
function note(inset) {
  return {
    texts: [{ text: 'First' }, { text: 'Second' }],
    margins: { insetmode: 'custom', inset },
  };
}

test('boxed note margins are read as numbers and detached without coercion', async () => {
  const { book, cell } = makeCell();
  let calls = 0;
  const box = runInNewContext('new Number(0.2)');
  box.valueOf =
    box.toString =
    box[Symbol.toPrimitive] =
      () => {
        calls++;
        throw new Error('unexpected coercion');
      };
  const input = note([0.1, box, new Number(0.3), 0.4]);
  cell.note = input;
  assert.notEqual(cell.note, input);
  assert.equal(input.margins.inset[1], box);
  assert.deepEqual(cell.note.margins.inset, [0.1, 0.2, 0.3, 0.4]);
  input.margins.inset[1] = 0.9;
  cell.note.margins.inset[2] = 0.8;
  cell.note.texts[0].text = 'Edited';
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet(1).getCell(1, 1).note;
  assert.equal(loaded.texts[0].text, 'Edited');
  assert.deepEqual(loaded.margins.inset, [0.1, 0.2, 0.8, 0.4]);
  assert.equal(calls, 0);
});

test('replacement checks every margin and rejects impostors before changing the live note', () => {
  const { cell } = makeCell();
  const original = note([0, 1, 2, 3]);
  cell.note = original;
  let calls = 0;
  const fake = {
    valueOf() {
      calls++;
      return 1;
    },
    [Symbol.toStringTag]: 'Number',
  };
  for (const invalid of [
    fake,
    {},
    null,
    '1',
    true,
    new Number(-1),
    new Number(Infinity),
    new Number(NaN),
    new Number(10001),
  ]) {
    assert.throws(() => {
      cell.note = note([0, invalid, 2, 3]);
    }, /Invalid note margins/);
    assert.equal(cell.note, original);
  }
  assert.equal(calls, 0);
});

test('boxing is detected on a single capture of the supplied margin array', () => {
  const { cell } = makeCell();
  const inset = [0, 1, 2, 3];
  let reads = 0;
  Object.defineProperty(inset, '2', {
    get() {
      reads++;
      return new Number(2);
    },
  });
  cell.note = note(inset);
  assert.equal(reads, 1);
  assert.deepEqual(cell.note.margins.inset, [0, 1, 2, 3]);
});
