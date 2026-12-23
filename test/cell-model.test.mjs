import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, ValueType } from 'excelts';
test('cell models describe typed values, rich strings, notes, links and formula results', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.addRow([
    null,
    2,
    'text',
    false,
    new Date('2024-03-01'),
    { text: 'Visit', hyperlink: 'https://example.org/', tooltip: 'Link' },
    { formula: '1-1', result: 0 },
    { error: '#DIV/0!' },
    { richText: [{ text: 'Rich', font: { bold: true } }] },
  ]);
  row.getCell(1).note = 'plain';
  row.getCell(2).font = { bold: true };
  assert.deepEqual(
    row.model.cells.map((c) => c.type),
    [0, 2, 3, 9, 4, 5, 6, 10, 3],
  );
  const model = row.model;
  assert.equal(model.cells[0].comment.note.texts[0].text, 'plain');
  assert.equal(model.cells[5].tooltip, 'Link');
  assert.equal(model.cells[6].result, 0);
  assert.equal(model.cells[8].value.richText[0].font.bold, true);
  model.cells[4].value.setTime(0);
  model.cells[1].style.font.bold = false;
  model.cells[8].value.richText[0].text = 'Modified';
  assert.equal(row.getCell(5).value.getUTCFullYear(), 2024);
  assert.equal(row.getCell(2).font.bold, true);
  assert.equal(row.getCell(9).text, 'Rich');
  sheet.getRow(3).model = model;
  assert.equal(sheet.getCell('B3').font.bold, false);
  assert.equal(sheet.getCell('I3').text, 'Modified');
  assert.equal(sheet.getCell('G3').result, 0);
  assert.equal(sheet.getCell('A3').note, 'plain');
  assert.equal(sheet.getCell('B3').model.address, 'B3');
});
test('row models are sparse and replacements validate all cells and properties first', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet(),
    row = sheet.getRow(4);
  assert.equal(row.model, null);
  row.getCell(3).value = 'Keep';
  row.getCell(7).value = 0;
  row.height = 30;
  row.hidden = true;
  row.outlineLevel = 2;
  const before = row.model;
  assert.deepEqual([before.min, before.max, before.cells.length], [3, 7, 2]);
  for (const invalid of [
    { ...before, height: -1 },
    { ...before, cells: [...before.cells, before.cells[0]] },
    { ...before, cells: [before.cells[0], { ...before.cells[1], type: ValueType.Boolean }] },
    { ...before, cells: [{ ...before.cells[0], address: 'A0' }] },
  ]) {
    assert.throws(() => {
      row.model = invalid;
    });
    assert.deepEqual(row.model, before);
  }
  row.model = null;
  assert.equal(row.model, null);
  row.model = before;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet().getRow(4);
  assert.equal(loaded.height, 30);
  assert.equal(loaded.hidden, true);
  assert.equal(loaded.outlineLevel, 2);
  assert.equal(loaded.getCell(7).value, 0);
});
test('invalid cell model edits and merge changes leave the original cell and anchor intact', () => {
  const s = new Workbook().addWorksheet(),
    cell = s.getCell('A1');
  cell.value = 'Keep';
  cell.note = 'Check';
  const before = cell.model;
  for (const patch of [
    { type: ValueType.Boolean },
    { style: { font: { size: 0 } } },
    { comment: { type: 'note', note: { texts: [{ text: 7 }] } } },
    { type: ValueType.Hyperlink, hyperlink: 'file:///x', text: 'Bad' },
  ]) {
    assert.throws(() => {
      cell.model = { ...before, ...patch };
    });
    assert.deepEqual(cell.model, before);
  }
  s.mergeCells('A1:B2');
  const child = s.getCell('B2');
  assert.deepEqual(child.model, { address: 'B2', type: ValueType.Merge, master: 'A1', style: {} });
  assert.throws(() => {
    child.model = before;
  });
  assert.throws(() => {
    s.getRow(1).model = null;
  });
  assert.equal(cell.value, 'Keep');
  assert.equal(child.master, cell);
});
test('shared and array formula models survive detached row replacement', () => {
  const s = new Workbook().addWorksheet();
  s.fillFormula('A1:A3', 'B1+1', [1, 2, 3]);
  assert.equal(s.getCell('A2').model.sharedFormula, 'A1');
  for (const n of [1, 2, 3]) s.getRow(n).model = s.getRow(n).model;
  assert.equal(s.getCell('A2').formula, 'B2+1');
  assert.equal(s.getCell('A2').result, 2);
  s.fillFormula('C1:C2', 'ROW(C1:C2)', [1, 2], 'array');
  const m = s.getCell('C1').model;
  s.getCell('C1').model = m;
  assert.equal(s.getCell('C1').value.shareType, 'array');
});
