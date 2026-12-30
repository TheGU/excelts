import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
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

function withoutLinkFlags(book) {
  const model = book.model;
  for (const row of model.worksheets[0].rows) for (const cell of row.cells) delete cell.directMerge;
  return model;
}

test('unmarked ExcelJS links resolve later masters and keep shared and equal styles distinct', () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Links');
  const master = sheet.getCell('C3');
  master.value = 'Title';
  master.font = { bold: true };
  sheet.getCell('B2').merge(master);
  sheet.getCell('E3').font = { bold: true };
  sheet.getCell('E3').merge(master, true);
  sheet.mergeCells('G1:H2');
  sheet.getCell('H2');
  const model = withoutLinkFlags(source);
  const book = new Workbook();
  book.model = model;
  const tab = book.getWorksheet();
  const shared = tab.getCell('B2'),
    independent = tab.getCell('E3');
  const anchor = tab.getCell('C3');
  assert.equal(shared.master, anchor);
  assert.equal(independent.master, anchor);
  assert.equal(shared.style, anchor.style);
  assert.notEqual(independent.style, anchor.style);
  assert.equal(shared.model.directMerge, 'shared');
  assert.equal(independent.model.directMerge, 'independent');
  assert.deepEqual(tab.model.merges, ['G1:H2']);
  assert.equal(tab.getCell('H2').master.address, 'G1');
  shared.font.italic = true;
  independent.value = 'Changed';
  assert.equal(anchor.font.italic, true);
  assert.equal(independent.font.italic, undefined);
  assert.equal(shared.value, 'Changed');
  assert.equal(master.value, 'Title');
  assert.equal(master.font.italic, undefined);
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.getWorksheet().getCell('B2').master.value, 'Changed');
  shared.unmerge();
  assert.equal(anchor.isMerged, true);
  independent.unmerge();
  assert.equal(anchor.isMerged, false);
});

test('unmarked links to an allocated blank master survive worksheet import and export', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Links');
  sheet.getCell('B1').merge(sheet.getCell('A1'));
  sheet.getCell('C1').merge(sheet.getCell('A1'));
  const model = withoutLinkFlags(book).worksheets[0];
  sheet.model = model;
  const follower = sheet.getCell('C1');
  assert.equal(follower.master, sheet.getCell('A1'));
  assert.equal(follower.value, null);
  follower.font = { italic: true };
  follower.value = 'updated';
  assert.equal(sheet.getCell('B1').font.italic, true);
  const { loaded } = await save(book);
  assert.deepEqual(loaded.model.merges, ['A1:C1']);
  assert.equal(loaded.getCell('C1').value, 'updated');
  assert.equal(loaded.getCell('A1').font.italic, true);
});

test('unmarked links reject dangling, ranged, cyclic and conflicting masters before replacement', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Links');
  const master = sheet.getCell('A1');
  master.value = 2;
  sheet.getCell('B1').merge(master);
  sheet.getCell('C1').merge(master);
  sheet.mergeCells('D1:E1');
  sheet.getCell('E1');
  for (const [address, target, reverse] of [
    ['B1', 'Z9'],
    ['B1', 'A1:A2'],
    ['B1', 'Other!A1'],
    ['B1', 'B1'],
    ['B1', 'C1'],
    ['B1', 'C1', true],
    ['C1', 'B1'],
    ['B1', 'D1'],
    ['B1', 'E1'],
    ['E1', 'A1'],
  ]) {
    const model = withoutLinkFlags(book);
    const input = model.worksheets[0];
    input.rows[0].cells.find((cell) => cell.address === address).master = target;
    if (reverse) input.rows[0].cells.find((cell) => cell.address === target).master = address;
    assert.throws(
      () => {
        book.model = model;
      },
      address + ' -> ' + target,
    );
    assert.throws(
      () => {
        sheet.model = input;
      },
      address + ' -> ' + target,
    );
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(sheet.getCell('A1'), master);
    assert.equal(sheet.getCell('B1').master, master);
    assert.equal(sheet.getCell('E1').master.address, 'D1');
  }
});
