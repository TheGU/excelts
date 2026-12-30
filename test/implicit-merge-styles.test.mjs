import assert from 'node:assert/strict';
import test from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';

function styledCells(bytes) {
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  return Array.from(xml.matchAll(/<c r="([A-Z]+\d+)" s="\d+"/g), (m) => m[1]);
}
function layout() {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(3).numFmt = '0.00';
  sheet.getRow(4).font = { bold: true };
  sheet.getCell('B2').value = 'label';
  sheet.getCell('B2').font = { italic: true };
  sheet.mergeCells('B2:D4');
  return { book, sheet };
}
for (const cleared of [false, true])
  for (const visit of [false, true]) {
    test(`implicit merge formatting is independent of lookup (cleared=${cleared}, visit=${visit})`, async () => {
      const { book, sheet } = layout();
      if (visit) sheet.getCell('C3');
      if (cleared) sheet.unMergeCells('B2');
      const stored = () =>
        sheet.allocatedRows().map((r) => [r.number, r.allocatedCells().map((c) => c.address)]);
      const before = stored();
      const bytes = await book.xlsx.writeBuffer();
      assert.deepEqual(stored(), before);
      assert.deepEqual(
        styledCells(bytes),
        cleared
          ? ['B2', 'C2', 'C3', 'B4', 'C4', 'D4']
          : ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4'],
      );
      const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
      assert.equal(loaded.findCell('C4').numFmt, cleared ? '0.00' : undefined);
      assert.equal(loaded.findCell('C4').font.bold, cleared ? true : undefined);
      assert.equal(loaded.findCell('C4').font.italic, cleared ? undefined : true);
      assert.equal(loaded.findCell('C3').value, cleared ? null : 'label');
    });
  }

test('shared merge styles keep their original editor and explicit replacements take priority', async () => {
  const { book, sheet } = layout();
  sheet.getCell('B2').style = { font: { strike: true } };
  sheet.getCell('C3').style = { font: { bold: true } };
  sheet.getCell('D3').style = {};
  const bytes = await book.xlsx.writeBuffer();
  assert.deepEqual(styledCells(bytes), ['B2', 'C2', 'D2', 'B3', 'C3', 'B4', 'C4', 'D4']);
  const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(loaded.getCell('B2').font.strike, true);
  assert.equal(loaded.getCell('B3').font.italic, true);
  assert.equal(loaded.getCell('C3').font.bold, true);
  assert.equal(loaded.getCell('D3').font, undefined);
});

test('new merges mask cleared defaults and stored values remain in column order', async () => {
  const { book, sheet } = layout();
  sheet.unMergeCells('C3');
  sheet.getCell('A3').value = 11;
  sheet.getCell('F3').value = 12;
  sheet.getCell('B3').style = {};
  sheet.mergeCells('B3:C4');
  const bytes = await book.xlsx.writeBuffer();
  assert.deepEqual(styledCells(bytes), ['B2', 'C2', 'D4']);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.deepEqual([copy.getCell('A3').value, copy.getCell('F3').value], [11, 12]);
  assert.equal(copy.getCell('C4').master.address, 'B3');
});

test('document export bounds implicit styled cells across sheets and skips unstyled rectangles', async () => {
  const { book, sheet } = layout();
  for (const maxImplicitStyleCells of [-1, 0.5, NaN, Infinity, '8'])
    await assert.rejects(book.xlsx.writeBuffer({ maxImplicitStyleCells }), RangeError);
  await assert.rejects(book.xlsx.writeBuffer({ maxImplicitStyleCells: 7 }), /implicit.*style/i);
  assert.equal(styledCells(await book.xlsx.writeBuffer({ maxImplicitStyleCells: 8 })).length, 9);
  sheet.getCell('C3');
  assert.equal(styledCells(await book.xlsx.writeBuffer({ maxImplicitStyleCells: 7 })).length, 9);
  const other = book.addWorksheet();
  other.getCell('A1').font = { bold: true };
  other.mergeCells('A1:B1');
  await assert.rejects(book.xlsx.writeBuffer({ maxImplicitStyleCells: 7 }), /implicit.*style/i);
  assert.equal(
    styledCells(await book.xlsx.writeBuffer({ maxImplicitStyleCells: 0, useStyles: false })).length,
    0,
  );
  const huge = new Workbook();
  const grid = huge.addWorksheet();
  grid.mergeCells('A1:XFD1048576');
  assert.deepEqual(styledCells(await huge.xlsx.writeBuffer({ maxImplicitStyleCells: 0 })), []);
  grid.getCell('A1').font = { bold: true };
  await assert.rejects(huge.xlsx.writeBuffer(), /implicit.*style/i);
  assert.equal(grid.allocatedRows().length, 1);
});

test('independent merges project only intersecting styled axes and maintain XML order', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Layers');
  sheet.getColumn(10).font = { bold: true };
  sheet.getColumn(8).numFmt = '0.00';
  sheet.getRow(6).font = { italic: true };
  sheet.mergeCellsWithoutStyle('G5:K7');
  sheet.mergeCellsWithoutStyle('B3:D6');
  sheet.mergeCellsWithoutStyle('XFC2:XFD7');
  sheet.getCell('F6').font = { underline: true };
  const bytes = await book.xlsx.writeBuffer();
  assert.deepEqual(styledCells(bytes), [
    'H5',
    'J5',
    'B6',
    'C6',
    'D6',
    'F6',
    'G6',
    'H6',
    'I6',
    'J6',
    'K6',
    'XFC6',
    'XFD6',
    'H7',
    'J7',
  ]);
  const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(loaded.findCell('H6').numFmt, '0.00');
  assert.equal(loaded.findCell('J6').font.italic, true);
  assert.equal(loaded.findCell('J6').font.bold, undefined);
  assert.equal(loaded.findCell('XFD6').font.italic, true);
  assert.equal(sheet.allocatedRows().length, 4);
});

test('document model preparation observes the same generated style limit as a direct save', () => {
  const { book, sheet } = layout();
  sheet.unMergeCells('B2');
  const model = book.model;
  assert.throws(
    () => book.xlsx.prepareModel(model, { maxImplicitStyleCells: 4 }),
    /implicit.*style/i,
  );
  assert.doesNotThrow(() => book.xlsx.prepareModel(model, { maxImplicitStyleCells: 5 }));
});
