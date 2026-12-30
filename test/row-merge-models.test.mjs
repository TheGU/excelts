import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, ValueType } from '@thegu/excelts';

test('standalone row models include active followers without attaching cells to the grid', () => {
  for (const method of ['mergeCells', 'mergeCellsWithoutStyle']) {
    const sheet = new Workbook().addWorksheet();
    sheet.getColumn(3).font = { italic: true };
    sheet.getCell('B2').value = 'label';
    sheet.getCell('B2').font = { bold: true };
    sheet[method]('B2:D4');
    const row = sheet.getRow(3);
    row.getCell(7).value = 'end';
    const model = row.model;
    assert.deepEqual([model.min, model.max], [2, 7]);
    assert.deepEqual(
      model.cells.map((c) => [c.address, c.type, c.master]),
      [
        ['B3', ValueType.Merge, 'B2'],
        ['C3', ValueType.Merge, 'B2'],
        ['D3', ValueType.Merge, 'B2'],
        ['G3', ValueType.String, undefined],
      ],
    );
    assert.equal(row.allocatedCells().length, 1);
    if (method === 'mergeCells') {
      assert.equal(model.cells[1].style.font.bold, true);
      assert.equal(model.cells[1].style, model.cells[2].style);
      model.cells[1].style.font.bold = false;
      assert.equal(sheet.getCell('B2').font.bold, true);
    } else assert.equal(model.cells[1].style.font.italic, true);
    const untouched = row.model;
    row.getCell(3);
    assert.deepEqual(row.model, untouched);
    assert.throws(() => {
      row.model = model;
    }, /unmerge/i);
    const copy = new Workbook().addWorksheet().getRow(3);
    copy.model = model;
    assert.equal(copy.findCell(3), undefined);
    assert.equal(copy.findCell(7).value, 'end');
    assert.equal(copy.cellCount, 7);
  }
});

test('cleared positions keep their styles and an active merge takes priority in a row snapshot', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getColumn(4).numFmt = '0.00';
  sheet.mergeCells('B2:F5');
  sheet.unMergeCells('D3');
  sheet.getCell('C2').value = 'active';
  sheet.mergeCells('C2:E3');
  const row = sheet.getRow(3);
  const model = row.model;
  assert.deepEqual(
    model.cells.map((c) => c.master),
    [undefined, 'C2', 'C2', 'C2', undefined],
  );
  assert.equal(row.allocatedCells().length, 0);
  sheet.unMergeCells('C3');
  const cleared = row.model;
  assert.deepEqual(
    cleared.cells.map((c) => c.address),
    ['B3', 'C3', 'D3', 'E3', 'F3'],
  );
  assert.ok(cleared.cells.every((c) => c.type === ValueType.Null));
  assert.equal(cleared.cells[2].style.numFmt, '0.00');
  const copy = new Workbook().addWorksheet().getRow(3);
  copy.model = cleared;
  assert.deepEqual(copy.model, cleared);
  assert.equal(copy.cellCount, 6);
  assert.equal(copy.actualCellCount, 0);
  assert.equal(copy.findCell(1), undefined);
  assert.equal(copy.findCell(4).value, null);
});

test('standalone row assignment skips direct links and rejects malformed records atomically', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('B2').value = 'anchor';
  sheet.getCell('D3').merge(sheet.getCell('B2'));
  const model = sheet.getRow(3).model;
  const copy = new Workbook().addWorksheet().getRow(3);
  copy.values = ['keep'];
  const record = model.cells[0];
  for (const cells of [
    [record, record],
    [{ ...record, master: 'D3' }],
    [{ ...record, master: 'invalid' }],
    [{ ...record, master: undefined }],
    [{ ...record, address: 'A4' }],
    [record, { ...record, type: ValueType.Null }],
  ]) {
    assert.throws(() => {
      copy.model = { ...model, cells };
    });
    assert.equal(copy.getCell(1).value, 'keep');
  }
  copy.model = model;
  assert.equal(copy.model, null);
  assert.equal(copy.findCell(4), undefined);
});

test('a full-sheet merge projects just one row and leaves workbook snapshots compact', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.mergeCells('A1:XFD1048576');
  const row = sheet.getRow(1048576);
  for (const merged of [true, false]) {
    if (!merged) sheet.unMergeCells('B2');
    const model = row.model;
    assert.equal(model.cells.length, 16384);
    assert.equal(model.cells.at(-1).address, 'XFD1048576');
    assert.equal(model.cells.at(-1).master, merged ? 'A1' : undefined);
    assert.equal(row.allocatedCells().length, 0);
    assert.equal(sheet.allocatedRows().length, 2);
    assert.equal(book.model.worksheets[0].rows.length, 1);
    assert.equal(sheet.model.rows[0].cells.length, 1);
  }
});
