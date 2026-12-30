import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, ValueType, stream } from '@thegu/excelts';

const data = { a: 1, b: ['x"y', null], at: new Date('2024-01-02T03:04:05Z') };
const text = '{"a":1,"b":["x\\"y",null],"at":"2024-01-02T03:04:05.000Z"}';

test('a record or array is a JSON string value with the caller object behind it', () => {
  const sheet = new Workbook().addWorksheet();
  for (const [raw, json] of [
    [data, text],
    [[1, 2], '[1,2]'],
    [{}, '{}'],
    [{ text: 't' }, '{"text":"t"}'],
    [{ result: 3 }, '{"result":3}'],
  ]) {
    const cell = sheet.getCell('A1');
    cell.value = raw;
    assert.equal(cell.value, raw);
    assert.equal(cell.type, ValueType.String);
    assert.equal(cell.effectiveType, ValueType.String);
    assert.deepEqual([cell.text, cell.toCsvString(), cell.result], [json, json, undefined]);
    assert.deepEqual(cell.model, {
      address: 'A1',
      type: ValueType.String,
      value: json,
      rawValue: raw,
      style: {},
    });
  }
});

test('JSON text is fixed at assignment for document, streaming and model output', async () => {
  for (const streaming of [false, true]) {
    const raw = structuredClone(data);
    const book = streaming ? new stream.xlsx.WorkbookWriter({}) : new Workbook();
    const sheet = book.addWorksheet('J');
    const row = sheet.addRow([raw]);
    raw.a = 2;
    assert.equal(row.getCell(1).text, text);
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const copy = await new Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet().getCell('A1').value, text);
    if (!streaming) {
      const restored = new Workbook();
      restored.model = book.model;
      assert.equal(restored.getWorksheet().getCell('A1').value, text);
    }
  }
});

test('CSV follows the ExcelJS default mapping for JSON values and merges', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addRow([[1, 2], { text: 't' }, { result: 3 }]);
  sheet.mergeCells('A2:B2');
  sheet.getCell('A2').value = { a: 1 };
  assert.equal(
    strFromU8(new Uint8Array(await book.csv.writeBuffer())),
    '"[1,2]",t,3\n"{""a"":1}","{""a"":1}"',
  );
  const seen = [];
  await book.csv.writeBuffer({ map: (value) => (seen.push(value), '') });
  assert.deepEqual(seen.slice(3), [{ a: 1 }, { a: 1 }]);
});

test('values that JSON cannot hold are rejected without changing the cell', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  cell.value = 'old';
  const cycle = {};
  cycle.self = cycle;
  for (const value of [
    cycle,
    { n: 1n },
    { f() {} },
    { s: Symbol('s') },
    { toJSON: () => undefined },
  ])
    assert.throws(() => {
      cell.value = value;
    }, TypeError);
  assert.throws(() => {
    cell.value = { long: 'x'.repeat(32767) };
  }, RangeError);
  assert.throws(() => {
    cell.value = { formula: true };
  }, TypeError);
  assert.equal(cell.value, 'old');
});

test('a String object from any realm is stored as a string', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addRow([new String('x'), runInNewContext('new String("y")'), new String('')]);
  const check = (target) => {
    for (const [i, value] of ['x', 'y', ''].entries()) {
      const cell = target.getCell(1, i + 1);
      assert.equal(cell.value, value);
      assert.equal(cell.type, ValueType.String);
    }
  };
  check(sheet);
  check((await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet());
});
