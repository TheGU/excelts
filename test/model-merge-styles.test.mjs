import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

function make() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Merged');
  const master = sheet.getCell('B2');
  master.value = 'master';
  master.font = { bold: true };
  sheet.mergeCells('B2:D4');
  return { book, sheet, master };
}

for (const kind of ['worksheet', 'workbook']) {
  for (const replace of [false, true]) {
    test(`${kind} copies the original merge style before any follower lookup (replace=${replace})`, async () => {
      const { book, sheet, master } = make();
      if (replace) master.style = { font: { italic: true } };
      const copy = new Workbook();
      if (kind === 'workbook') copy.model = book.model;
      else copy.addWorksheet().model = sheet.model;
      const output = copy.getWorksheet();
      assert.equal(output.allocatedRows().length, 1);
      const loaded = (await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())).getWorksheet();
      assert.equal(loaded.getCell('D4').font?.bold, true);
      const anchor = output.getCell('B2');
      const follower = output.getCell('C3');
      assert.equal(follower.master, anchor);
      assert.equal(follower.font.bold, true);
      assert.equal(follower.style === anchor.style, !replace);
      follower.font.strike = true;
      assert.equal(output.getCell('D4').style, follower.style);
      assert.equal(anchor.font.strike, replace ? undefined : true);
      assert.equal(sheet.getCell('C3').font.strike, undefined);
      output.unMergeCells('C3');
      assert.equal(follower.font, undefined);
      assert.equal(output.model.sharedMergeStyles, undefined);
    });
  }
}

test('compact styles alias detached cell models and survive overrides and repeated copies', () => {
  const { book, sheet, master } = make();
  sheet.getCell('C2');
  sheet.getCell('C3').style = { numFmt: '0.00' };
  const model = book.model;
  const tab = model.worksheets[0];
  const [entry] = tab.sharedMergeStyles;
  assert.equal(entry.ref, 'B2:D4');
  assert.equal(entry.style, tab.rows[0].cells[0].style);
  assert.equal(entry.style, tab.rows[0].cells[1].style);
  entry.style.font.italic = true;
  assert.equal(master.font.italic, undefined);
  tab.rows[0].cells[0].style = { font: { strike: true } };
  book.model = model;
  entry.style.font.italic = false;
  book.model = book.model;
  const copied = book.getWorksheet();
  assert.equal(copied.getCell('D4').font.italic, true);
  assert.equal(copied.getCell('D4').style, copied.getCell('C2').style);
  assert.equal(copied.getCell('B2').font.strike, true);
  assert.equal(copied.getCell('C3').numFmt, '0.00');
  assert.equal(copied.getCell('C3').font, undefined);
});

test('unvisited merge positions share styles across sheets even after both masters detach', () => {
  const { book, sheet, master } = make();
  const other = book.addWorksheet();
  other.getCell('A1').style = master.style;
  other.mergeCells('A1:C2');
  master.style = {};
  other.getCell('A1').style = {};
  book.model = book.model;
  const first = book.getWorksheet(1).getCell('C3');
  first.style.numFmt = '0.00';
  assert.equal(book.getWorksheet(2).getCell('B2').style, first.style);
  assert.equal(sheet.getCell('C3').numFmt, undefined);
  // A setter covers the followers of its own merge, read or not.
  first.numFmt = '0%';
  assert.equal(book.getWorksheet(1).getCell('D4').numFmt, '0%');
  assert.equal(book.getWorksheet(2).getCell('B2').numFmt, '0.00');
  assert.equal(book.getWorksheet(2).getCell('C2').numFmt, '0.00');
});

test('independent merges, single cells and old models keep their original defaults', () => {
  const { sheet } = make();
  sheet.getColumn(6).numFmt = '0.00';
  sheet.mergeCellsWithoutStyle('E2:G4');
  sheet.mergeCells('H1:H1');
  const model = sheet.model;
  assert.deepEqual(
    model.sharedMergeStyles.map((x) => x.ref),
    ['B2:D4'],
  );
  sheet.model = model;
  assert.equal(sheet.getCell('F3').numFmt, '0.00');
  delete model.sharedMergeStyles;
  sheet.model = model;
  assert.equal(sheet.getCell('D4').font, undefined);
});

test('invalid merge style metadata leaves both model receivers unchanged', () => {
  const { book, sheet, master } = make();
  sheet.mergeCells('F1:F1');
  const good = { ref: 'B2:D4', style: { font: { bold: true } } };
  for (const entries of [
    null,
    {},
    [null],
    [good, good],
    [{ ...good, ref: 'B2:D3' }],
    [{ ...good, ref: 'F1:F1' }],
    [{ ref: 'B2:D4' }],
    [{ ...good, style: [] }],
    [{ ...good, style: { numFmtId: -1 } }],
  ]) {
    const model = book.model;
    model.worksheets[0].sharedMergeStyles = entries;
    assert.throws(() => {
      book.model = model;
    }, /merge style|format ID|model style/i);
    assert.throws(() => {
      sheet.model = model.worksheets[0];
    }, /merge style|format ID|model style/i);
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(sheet.getCell('B2'), master);
  }
});

test('a full-sheet merge needs only one detached style and one stored cell', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').font = { bold: true };
  sheet.mergeCells('A1:XFD1048576');
  book.model = book.model;
  const output = book.getWorksheet();
  assert.equal(output.allocatedRows().length, 1);
  assert.equal(output.model.sharedMergeStyles.length, 1);
  assert.equal(output.model.rows[0].cells.length, 1);
  await assert.rejects(book.xlsx.writeBuffer({ maxImplicitStyleCells: 1 }), RangeError);
  assert.equal(output.getCell('XFD1048576').style, output.getCell('A1').style);
});

test('prepared model parts use the same compact merge budget as direct output', () => {
  const { book } = make();
  const model = book.model;
  assert.throws(
    () => book.xlsx.prepareModel(model, { maxImplicitStyleCells: 7 }),
    /implicit.*style/i,
  );
  assert.doesNotThrow(() => book.xlsx.prepareModel(model, { maxImplicitStyleCells: 8 }));
});
