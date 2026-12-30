import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

function rejectDestroy(sheet) {
  assert.throws(() => sheet.destroy(), { name: 'Error', message: 'Invalid Operation: destroy' });
}

test('streaming worksheet destruction cannot drop buffered or committed rows', async () => {
  const book = new stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Original');
  const other = book.addWorksheet('Other');
  try {
    rejectDestroy(sheet);
    const pending = sheet.addRow([17]);
    rejectDestroy(sheet);
    pending.commit();
    rejectDestroy(sheet);
    assert.equal(book.getWorksheet(sheet.id), sheet);
    sheet.addRow(['kept']).commit();
    sheet.commit();
    rejectDestroy(sheet);
    other.addRow(['next']).commit();
    await book.commit();
    rejectDestroy(sheet);
    const loaded = await new Workbook().xlsx.load(book.stream.toBuffer());
    assert.deepEqual(
      loaded.worksheets.map((tab) => tab.name),
      ['Original', 'Other'],
    );
    assert.equal(loaded.getWorksheet('Original').getCell('A1').value, 17);
    assert.equal(loaded.getWorksheet('Original').getCell('A2').value, 'kept');
    assert.equal(loaded.getWorksheet('Other').getCell('A1').value, 'next');
  } finally {
    if (!other.committed) book.abort();
  }
});

test('reader destroy throws without invoking workbook removal or interrupting row processing', async () => {
  const owner = new Workbook();
  const first = owner.addWorksheet('Kept');
  const xml =
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>42</v></c></row><row r="2"><c r="A2"><v>7</v></c></row></sheetData></worksheet>';
  owner.removeWorksheetEx = () => assert.fail('should never invoke removal');
  const reader = new stream.xlsx.WorksheetReader({
    workbook: owner,
    id: 1,
    entry: Readable.from([xml]),
    options: {},
  });
  rejectDestroy(reader);
  const rows = [];
  for await (const row of reader) {
    rejectDestroy(reader);
    rows.push(row.getCell(1).value);
  }
  rejectDestroy(reader);
  assert.deepEqual(rows, [42, 7]);
  assert.equal(owner.getWorksheet(1), first);
});

test('document sheet destruction and explicit streaming removal remain available', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Original');
  original.destroy();
  assert.equal(book.getWorksheet('Original'), undefined);
  const writer = new stream.xlsx.WorkbookWriter();
  const removed = writer.addWorksheet('Removed');
  removed.addRow(['unused']).commit();
  const kept = writer.addWorksheet('Kept');
  kept.addRow(['visible']).commit();
  writer.removeWorksheet(removed.id);
  await writer.commit();
  const loaded = await new Workbook().xlsx.load(writer.stream.toBuffer());
  assert.deepEqual(
    loaded.worksheets.map((s) => s.name),
    ['Kept'],
  );
});
