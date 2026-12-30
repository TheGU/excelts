import assert from 'node:assert/strict';
import test from 'node:test';
import { Anchor, Workbook, ModelContainer, ValueType, stream } from '@thegu/excelts';
import { png } from './image-examples.mjs';

test('cell constructors expose the same value type codes in document and streaming rows', async () => {
  const book = new Workbook(),
    writer = new stream.xlsx.WorkbookWriter({});
  for (const owner of [book, writer]) {
    const row = owner.addWorksheet('Data').addRow([1, true, 'Text', { formula: '1+1', result: 2 }]);
    for (const [offset, name] of ['Number', 'Boolean', 'String', 'Formula'].entries()) {
      const cell = row.getCell(offset + 1);
      assert.equal(cell.constructor.Types, ValueType);
      assert.equal(cell.constructor.Types[name], cell.type);
    }
  }
  await writer.commit();
});

test('relationship constants are shared by XLSX adapters without affecting plain objects or CSV', () => {
  const book = new Workbook();
  const table = book.xlsx.constructor.RelType;
  assert.ok(table);
  assert.equal(Object.keys(table).length, 13);
  assert.equal(
    table.ExtenderProperties,
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
  );
  assert.equal(
    table.CoreProperties,
    'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  );
  assert.equal(new ModelContainer().xlsx.constructor.RelType, table);
  assert.throws(() => {
    table.Image = 'modified';
  }, TypeError);
  assert.equal(Object.RelType, undefined);
  assert.equal(book.csv.constructor.RelType, undefined);
  assert.equal(Object.hasOwn(book.xlsx, 'constructor'), false);
  assert.equal(JSON.stringify(book.xlsx), '{}');
});

test('anchor conversion preserves existing instances and nullish values', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Pictures');
  const id = book.addImage({ extension: 'png', buffer: png });
  sheet.addImage(id, 'B2:C3');
  const anchor = sheet.getImages()[0].range.tl;
  for (const item of [null, undefined, anchor, new Anchor()])
    assert.equal(anchor.constructor.asInstance(item), item);
  assert.equal(Anchor.asInstance(), undefined);
  assert.equal(Anchor.asInstance(anchor).worksheet, sheet);
});

test('standalone anchor conversion captures native and fractional positions without aliasing input', () => {
  const coords = { col: 1.5, row: 2.25 };
  const anchor = Anchor.asInstance(coords);
  coords.col = 7;
  assert.equal(anchor.worksheet, undefined);
  assert.deepEqual(anchor.model, {
    nativeCol: 1,
    nativeColOff: 304800,
    nativeRow: 2,
    nativeRowOff: 47625,
  });
  const copy = Anchor.asInstance(anchor.model);
  assert.deepEqual(copy.model, anchor.model);
  copy.row = 5;
  assert.equal(anchor.row, 2.25);
  assert.throws(() => Anchor.asInstance({ col: -1, row: 0 }), RangeError);
  assert.throws(() => Anchor.asInstance({ nativeCol: 1 }), RangeError);
});
