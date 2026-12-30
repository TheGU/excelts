import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

function make(book = new Workbook(), formula = false) {
  const sheet = book.addWorksheet();
  const master = sheet.getCell('B2');
  const date = new Date('2024-02-03T00:00:00Z');
  master.value = formula ? { formula: 'DATE(2024,2,3)', result: date } : date;
  sheet.mergeCells('B2:D4');
  return { book, sheet, master, date };
}
for (const formula of [false, true]) {
  test(`unvisited and stored date followers share only the exported format (formula=${formula})`, async () => {
    const { book, sheet, master, date } = make(new Workbook(), formula);
    const stored = sheet.getCell('C3');
    const out = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(out.getCell('B2').numFmt, 'mm-dd-yy');
    assert.equal(out.getCell('C3').numFmt, 'mm-dd-yy');
    assert.equal(out.getCell('D4').numFmt, 'mm-dd-yy');
    assert.deepEqual(formula ? out.getCell('D4').result : out.getCell('D4').value, date);
    assert.equal(master.numFmt, undefined);
    assert.equal(stored.numFmt, undefined);
    assert.equal(sheet.allocatedRows().length, 2);
    master.value = 1;
    const changed = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(changed.getCell('D4').numFmt, undefined);
    assert.equal(changed.getCell('D4').value, 1);
  });
}
test('automatic date formats leave detached and independent styles unchanged', async () => {
  const { book, sheet, master, date } = make();
  const old = sheet.getCell('C3');
  master.style = { font: { bold: true } };
  sheet.getCell('E2').value = date;
  sheet.mergeCellsWithoutStyle('E2:G4');
  sheet.getCell('F3').numFmt = '0.00';
  const result = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.notEqual(master.style, old.style);
  assert.equal(result.getCell('B2').numFmt, 'mm-dd-yy');
  for (const address of ['C3', 'D4', 'G4']) assert.equal(result.getCell(address).numFmt, undefined);
  assert.equal(result.getCell('F3').numFmt, '0.00');
});
test('writing automatic date styles counts generated records and respects disabled styles', async () => {
  const { book, sheet, date } = make();
  sheet.getCell('C3');
  book.model = book.model;
  await assert.rejects(book.xlsx.writeBuffer({ maxImplicitStyleCells: 6 }), /implicit.*style/i);
  const out = (
    await new Workbook().xlsx.load(await book.xlsx.writeBuffer({ maxImplicitStyleCells: 7 }))
  ).getWorksheet();
  assert.equal(out.getCell('D4').numFmt, 'mm-dd-yy');
  const plain = (
    await new Workbook().xlsx.load(
      await book.xlsx.writeBuffer({ useStyles: false, maxImplicitStyleCells: 0 }),
    )
  ).getWorksheet();
  assert.deepEqual(plain.getCell('B2').value, date);
  assert.equal(plain.getCell('C3').numFmt, undefined);
  assert.equal(plain.getCell('D4').numFmt, undefined);
});
test('streaming styles follow a date through row commits and a detached follower', async () => {
  for (const useStyles of [false, true]) {
    const { book, sheet, date } = make(new stream.xlsx.WorkbookWriter({ useStyles }), true);
    sheet.getCell('C3').style = { font: { bold: true } };
    sheet.getRow(2).commit();
    sheet.getRow(3).commit();
    await book.commit();
    const out = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
    assert.deepEqual(out.getCell('B2').result, date);
    assert.equal(out.getCell('C3').numFmt, undefined);
    assert.equal(out.getCell('D4').numFmt, useStyles ? 'mm-dd-yy' : undefined);
  }
});
