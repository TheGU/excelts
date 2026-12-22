import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';
import { strFromU8, unzipSync } from 'fflate';

async function save(book) {
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  return { xml, loaded };
}

test('complete direct rectangles and worksheet merges coexist without changing live links', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.mergeCells('A1:B2');
  sheet.getCell('A1').value = 'ordinary';
  const master = sheet.getCell('E2');
  master.value = 0;
  master.font = { italic: true };
  const independent = sheet.getCell('F3');
  independent.font = { bold: true };
  independent.merge(master, true);
  sheet.getCell('F2').merge(master);
  sheet.getCell('E3').merge(master);
  sheet.getCell('H2').value = false;
  sheet.getCell('H3').merge(sheet.getCell('H2'));
  const before = sheet.model.merges;
  const { loaded } = await save(book);
  assert.deepEqual(loaded.model.merges.sort(), ['A1:B2', 'E2:F3', 'H2:H3']);
  assert.equal(loaded.getCell('B2').value, 'ordinary');
  assert.equal(loaded.getCell('F3').value, 0);
  assert.equal(loaded.getCell('F3').font.bold, true);
  assert.equal(loaded.getCell('E3').font.italic, true);
  assert.equal(loaded.getCell('H3').value, false);
  assert.deepEqual(sheet.model.merges, before);
  assert.equal(independent.master, master);
  independent.release();
  independent.value = 'separate';
  const second = (await save(book)).loaded;
  assert.deepEqual(second.model.merges.sort(), ['A1:B2', 'H2:H3']);
  assert.equal(second.getCell('F3').value, 'separate');
  assert.equal(sheet.getCell('F2').master, master);
});

for (const [master, follower] of [
  ['B2', 'C2'],
  ['B2', 'B3'],
]) {
  test('a blank master contributes to the saved extent of ' + master + ':' + follower, async () => {
    const book = new Workbook(),
      sheet = book.addWorksheet();
    sheet.getCell(follower).merge(sheet.getCell(master));
    const { xml, loaded } = await save(book);
    assert.ok(xml.includes('<dimension ref="' + master + ':' + follower + '"/>'));
    assert.equal(loaded.getCell(follower).master.address, master);
    assert.equal(loaded.getCell(follower).value, null);
    assert.equal(sheet.hasMerges, false);
  });
}

test('sparse, reversed and oversized links never merge unrelated cells or fill holes', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('C2').value = 'start';
  sheet.getCell('D2').value = 'keep';
  sheet.getCell('E2').merge(sheet.getCell('C2'));
  sheet.getCell('C3').value = 'right';
  sheet.getCell('B3').merge(sheet.getCell('C3'));
  sheet.getCell('D3').merge(sheet.getCell('C3'));
  sheet.getCell('A4').value = 'far';
  sheet.getCell('XFD1048576').merge(sheet.getCell('A4'));
  sheet.getCell('D5').addMergeRef();
  const { xml, loaded } = await save(book);
  assert.doesNotMatch(xml, /<mergeCells/);
  assert.equal(loaded.getCell('C3').value, 'right');
  assert.equal(loaded.getCell('D2').value, 'keep');
  assert.equal(sheet.findRow(500000), undefined);
  assert.equal(sheet.findCell('XFC1048576'), undefined);
});

test('direct links restored through a model produce the same document ranges', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('B1').value = 'label';
  sheet.getCell('C1').merge(sheet.getCell('B1'));
  sheet.getCell('D1').merge(sheet.getCell('B1'));
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.getWorksheet().hasMerges, false);
  const { loaded } = await save(copy);
  assert.deepEqual(loaded.model.merges, ['B1:D1']);
  assert.equal(loaded.getCell('D1').master.address, 'B1');
  assert.equal(loaded.getCell('D1').value, 'label');
});

test('direct links inside a table do not generate a conflicting merge', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addTable({
    name: 'Sales',
    ref: 'A1',
    columns: [{ name: 'Name' }, { name: 'Qty' }],
    rows: [['item', 2]],
  });
  sheet.getCell('B2').merge(sheet.getCell('A2'));
  const { xml, loaded } = await save(book);
  assert.doesNotMatch(xml, /<mergeCells/);
  assert.equal(loaded.getTable('Sales').name, 'Sales');
});
