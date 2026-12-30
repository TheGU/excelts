import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, unzipSync } from 'fflate';

function rowNumbers(bytes) {
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  return Array.from(xml.matchAll(/<row r="(\d+)"/g), (m) => Number(m[1]));
}

test('unmerge emits one row per released position even across overlapping row spans', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').value = 'before';
  sheet.getCell('H4').value = 'middle';
  sheet.getCell('A11').value = 'after';
  sheet.getRow(5).height = 22;
  sheet.getRow(6);
  sheet.getRow(9);
  sheet.getCell('D10');
  for (const ref of ['C4:E7', 'A2:B5', 'F3:G4', 'D7:D8']) {
    sheet.mergeCells(ref);
    sheet.unMergeCells(ref);
  }
  const before = sheet.allocatedRows().map((r) => [r.number, r.allocatedCells().length]);
  const bytes = await book.xlsx.writeBuffer();
  assert.deepEqual(rowNumbers(bytes), [1, 2, 3, 4, 5, 6, 7, 8, 10, 11]);
  assert.deepEqual(
    sheet.allocatedRows().map((r) => [r.number, r.allocatedCells().length]),
    before,
  );
  const limited = new Workbook();
  const previous = limited.addWorksheet('Keep');
  await assert.rejects(limited.xlsx.load(bytes, { limits: { maxRows: 9 } }), {
    code: 'LIMIT',
    limit: 'maxRows',
  });
  assert.equal(limited.getWorksheet(), previous);
  const restored = await new Workbook().xlsx.load(bytes, { limits: { maxRows: 10 } });
  const copy = restored.getWorksheet();
  assert.equal(copy.findRow(6).cellCount, 0);
  assert.equal(copy.findRow(8).cellCount, 0);
  assert.equal(copy.findRow(9), undefined);
  assert.equal(copy.findCell('H4').value, 'middle');
  assert.equal(copy.findRow(5).height, 22);
  assert.deepEqual(rowNumbers(await restored.xlsx.writeBuffer()), [1, 4, 5, 11]);
});

test('unmerge output follows edits and model copies, including holes and distant endpoints', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.mergeCells('E2:G5');
  sheet.unMergeCells('E3');
  sheet.getRow(4).values = [];
  sheet.spliceRows(1, 0, ['new']);
  sheet.mergeCells('XFC1048575:XFD1048576');
  sheet.unMergeCells('XFD1048576');
  const copy = new Workbook();
  copy.model = book.model;
  for (const current of [book, copy]) {
    const bytes = await current.xlsx.writeBuffer();
    assert.deepEqual(rowNumbers(bytes), [1, 3, 4, 6, 1048575, 1048576]);
    const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.equal(loaded.rowCount, 1048576);
    assert.equal(loaded.findRow(5), undefined);
    assert.equal(loaded.findRow(1048576).cellCount, 0);
  }
});
