import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const rich = () => ({
  texts: [
    { text: ' Bold ', font: { bold: true, color: { argb: 'FF112233' } } },
    { text: 'normal & 李' },
  ],
  margins: { insetmode: 'custom', inset: [0.1, 0.2, 0.3, 0.4] },
  protection: { locked: 'False', lockText: 'False' },
  editAs: 'oneCells',
});
test('plain and rich notes preserve blank cells and positioning across multiple sheets', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const data = rich();
  s.getCell('B2').note = ' blank & _x0041_ ';
  s.getCell('C4').note = data;
  data.texts[0].font.bold = false;
  s.getCell('C4').value = 12;
  assert.equal(s.dimensions.range, 'B2:C4');
  assert.equal(s.getCell('C4').note.texts[0].font.bold, true);
  assert.ok(Object.isFrozen(s.getCell('C4').note.margins.inset));
  w.addWorksheet().getCell('A1').note = 'other';
  const copy = await new Workbook().xlsx.load(await w.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('B2').note, ' blank & _x0041_ ');
  assert.equal(copy.getWorksheet().getCell('B2').value, null);
  assert.equal(copy.getWorksheet().getCell('C4').value, 12);
  assert.deepEqual(copy.getWorksheet().getCell('C4').note, rich());
  assert.equal(copy.getWorksheet(2).getCell('A1').note, 'other');
});
test('notes follow sparse moves and removing the last one removes both parts and relationships', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.getCell('C3').note = 'Hello';
  s.insertRow(2, []);
  s.spliceColumns(1, 1);
  assert.equal(s.getCell('B4').note, 'Hello');
  s.getCell('B4').note = undefined;
  assert.equal(s.getCell('B4').note, undefined);
  const files = unzipSync(await w.xlsx.writeBuffer());
  assert.ok(!Object.keys(files).some((p) => p.endsWith('.vml') || p.includes('comments')));
  assert.doesNotMatch(strFromU8(files['xl/worksheets/sheet1.xml']), /legacyDrawing/);
});
test('comments can share a worksheet with a hyperlink and a table', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.addTable({ ref: 'B2', name: 'Notes', columns: [{ name: 'Field' }], rows: [['Hi']] });
  s.getCell('A1').value = { text: 'Home', hyperlink: 'https://example.org' };
  s.getCell('A1').note = 'URL';
  const copy = (await new Workbook().xlsx.load(await w.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').note, 'URL');
  assert.equal(copy.getCell('A1').hyperlink, 'https://example.org');
  assert.equal(copy.getTable('Notes').name, 'Notes');
});
test('invalid note values, oversized imports and conflicting references roll back', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet(),
    c = sheet.getCell('A1');
  c.note = 'Original';
  for (const bad of [
    { texts: [] },
    { texts: [{ text: 'x' }], editAs: 'invalid' },
    { texts: [{ text: 'x' }], margins: { inset: [1, 2] } },
    { texts: [{ text: 'x' }], protection: { locked: 'bad' } },
  ])
    assert.throws(() => {
      c.note = bad;
    });
  assert.equal(c.note, 'Original');
  sheet.getCell('B2').note = 'Second';
  const bytes = await book.xlsx.writeBuffer();
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxNotes: 1 } }), { code: 'LIMIT' });
  const files = unzipSync(bytes),
    part = 'xl/comments1.xml';
  files[part] = strToU8(strFromU8(files[part]).replace('ref="B2"', 'ref="A1"'));
  await assert.rejects(book.xlsx.load(zipSync(files)));
  assert.equal(book.getWorksheet(), sheet);
});
