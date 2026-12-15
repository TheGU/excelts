import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, PaperSize } from 'excelts';

test('page setup derives fit mode and validates numeric input on assignment and export', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Fit', { pageSetup: { fitToWidth: 1, fitToHeight: 0 } });
  assert.equal(sheet.pageSetup.fitToPage, true);
  assert.equal(sheet.pageSetup.margins.left, 0.7);
  assert.equal(
    book.addWorksheet('Scale', { pageSetup: { fitToWidth: 2, scale: 90 } }).pageSetup.fitToPage,
    false,
  );
  assert.throws(() => book.addWorksheet('Invalid', { pageSetup: { scale: 0 } }));
  assert.throws(() => sheet.getRow(1).addPageBreak(5, 3));
  sheet.pageSetup.margins.left = NaN;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
});

test('print areas and titles bind by tab position even with apostrophes, commas and reused IDs', async () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const report = book.addWorksheet("R&D, O'Brien", {
    pageSetup: {
      paperSize: PaperSize.A4,
      orientation: 'landscape',
      printArea: 'A1:D8&&F1:H8',
      printTitlesRow: '1:2',
      printTitlesColumn: 'A:C',
      fitToWidth: 1,
      fitToHeight: 0,
      showGridLines: true,
      horizontalCentered: true,
      firstPageNumber: 3,
    },
  });
  book.removeWorksheet(first.id);
  book.addWorksheet('Last').pageSetup.printArea = 'B2:D8';
  report.getRow(5).addPageBreak(2, 9);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const sheet = copy.getWorksheet(report.name);
  assert.deepEqual(sheet.pageSetup, report.pageSetup);
  assert.equal(copy.getWorksheet('Last').pageSetup.printArea, 'B2:D8');
  assert.deepEqual(sheet.rowBreaks, [{ id: 5, min: 1, max: 8, man: 1 }]);
  assert.equal(sheet.findRow(5), undefined);
});

test('only bounded row, column and cell ranges are allowed for print names', async () => {
  for (const [key, value] of [
    ['printArea', 'XFE1:XFE2'],
    ['printArea', 'A1:Z2,other!A1'],
    ['printTitlesRow', '1:1048577'],
    ['printTitlesColumn', 'XFD:A'],
  ]) {
    const book = new Workbook();
    book.addWorksheet('Test').pageSetup[key] = value;
    await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  }
});
