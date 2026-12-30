import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

function layout(book = new Workbook()) {
  const sheet = book.addWorksheet();
  const master = sheet.getCell('B2');
  master.value = 'label';
  master.font = { italic: true };
  sheet.mergeCells('B2:D4');
  return { book, sheet, master };
}

test('row fields propagate to a shared merge even when no follower has a handle', async () => {
  const { book, sheet, master } = layout();
  const row = sheet.getRow(3);
  const font = { bold: true };
  row.font = font;
  row.alignment = { horizontal: 'center' };
  row.protection = { locked: false };
  row.border = { bottom: { style: 'double' } };
  row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF112233' } };
  row.numFmt = '0.00';
  assert.equal(master.font, font);
  assert.equal(master.alignment.horizontal, 'center');
  assert.equal(master.protection.locked, false);
  assert.equal(master.border.bottom.style, 'double');
  assert.equal(master.fill.fgColor.argb, 'FF112233');
  assert.equal(master.numFmt, '0.00');
  assert.equal(row.allocatedCells().length, 0);
  font.strike = true;
  const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(loaded.getCell('D4').font.strike, true);
  row.font = undefined;
  assert.equal(master.font, undefined);
  assert.equal(sheet.getCell('D4').font, undefined);
});

for (const kind of ['row', 'column']) {
  test(`${kind} edits intersect the original editor after a whole master style replacement`, () => {
    const { book, sheet, master } = layout();
    master.style = { font: { strike: true } };
    book.model = book.model;
    const copy = book.getWorksheet();
    const axis = kind === 'row' ? copy.getRow(2) : copy.getColumn(2);
    axis.numFmt = '0.00';
    assert.equal(copy.getCell('B2').numFmt, '0.00');
    assert.equal(copy.getCell('D4').numFmt, '0.00');
    assert.equal(copy.getCell('D4').font.italic, true);
    assert.equal(copy.getCell('B2').font.strike, true);
    assert.equal(sheet.getCell('D4').numFmt, undefined);
  });

  test(`${kind} setters skip the shared style when every intersecting follower was overridden`, () => {
    for (const complete of [false, true]) {
      const { sheet, master } = layout();
      const addresses = kind === 'row' ? ['B3', 'C3', 'D3'] : ['C2', 'C3', 'C4'];
      for (const address of addresses.slice(0, complete ? 3 : 2))
        sheet.getCell(address).style = { numFmt: '0%' };
      const axis = kind === 'row' ? sheet.getRow(3) : sheet.getColumn(3);
      axis.font = { bold: true };
      assert.equal(master.font.bold, complete ? undefined : true);
      for (const address of addresses) assert.equal(sheet.getCell(address).font.bold, true);
      assert.equal(sheet.getCell(addresses[0]).numFmt, '0%');
    }
  });
}

test('row formatting reaches only intersecting merges and leaves independent defaults local', () => {
  const { sheet, master } = layout();
  sheet.mergeCells('E3:G4');
  sheet.mergeCellsWithoutStyle('H2:I4');
  sheet.mergeCells('J4:J5');
  sheet.getRow(3).numFmt = '0.00';
  assert.equal(master.numFmt, '0.00');
  assert.equal(sheet.getCell('G4').numFmt, '0.00');
  assert.equal(sheet.getCell('H2').numFmt, undefined);
  assert.equal(sheet.getCell('I3').numFmt, '0.00');
  assert.equal(sheet.getCell('J5').numFmt, undefined);
  sheet.unMergeCells('C3');
  assert.equal(sheet.getCell('D4').numFmt, undefined);
  assert.equal(sheet.getCell('C3').numFmt, '0.00');
});

test('full-sheet axis edits do not materialize covered rows or columns', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'label';
  sheet.mergeCells('A1:XFD1048576');
  sheet.getCell('A1').style = {};
  sheet.getRow(1048576).numFmt = '0.00';
  sheet.getColumn(1).font = { bold: true };
  assert.equal(sheet.allocatedRows().length, 2);
  assert.ok(sheet.allocatedRows().every((r) => r.allocatedCells().length <= 1));
  assert.equal(sheet.getCell('XFD888888').numFmt, '0.00');
  assert.equal(sheet.getCell('XFD888888').font.bold, true);
  assert.equal(sheet.getCell('A1').numFmt, undefined);
});

test('editing a pending merge never rewrites previously committed rows', async () => {
  const { book, sheet } = layout(new stream.xlsx.WorkbookWriter({ useStyles: true }));
  sheet.getRow(2).commit();
  sheet.getRow(3).font = { bold: true };
  sheet.getColumn(2).numFmt = '0.00';
  assert.equal(sheet.findRow(2), undefined);
  await book.commit();
  const result = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(result.getCell('B2').font.italic, true);
  assert.equal(result.getCell('B2').numFmt, undefined);
  assert.equal(result.getCell('D4').font.bold, true);
  assert.equal(result.getCell('D4').numFmt, '0.00');
});
