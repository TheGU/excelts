import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from 'excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
import { Readable } from 'node:stream';

const sheetPath = 'xl/worksheets/sheet1.xml';
const rels = 'xl/worksheets/_rels/sheet1.xml.rels';
const link = { text: 'Other', hyperlink: "#'O''Brien & Co'!$A$2:B5", tooltip: 'Open “Report”' };
test('internal hyperlink ranges survive document and streaming exports', async () => {
  for (const book of [new Workbook(), new stream.xlsx.WorkbookWriter()]) {
    const sheet = book.addWorksheet('Index');
    sheet
      .addRow([
        link,
        { text: 'here', hyperlink: '#B3' },
        { text: 'other', hyperlink: '#Details!A1' },
      ])
      .commit();
    book.addWorksheet("O'Brien & Co").addRow([1]).commit();
    book.addWorksheet('Details').addRow([2]).commit();
    const bytes = book.commit
      ? await book.commit().then(() => book.stream.read())
      : await book.xlsx.writeBuffer();
    const parts = unzipSync(bytes);
    assert.match(
      strFromU8(parts[sheetPath]),
      /location="#&apos;O&apos;&apos;Brien &amp; Co&apos;!\$A\$2:B5"/,
    );
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(loaded.getWorksheet().getCell('A1').value, link);
    assert.equal(loaded.getWorksheet().getCell('B1').hyperlink, '#B3');
    assert.equal(loaded.getWorksheet().getCell('C1').hyperlink, '#Details!A1');
  }
});
test('location-only workbook links import without a relationship and reject conflicting destinations', async () => {
  const book = new Workbook();
  book.addWorksheet('Index').addRow([{ text: 'Data', hyperlink: '#Data!A1' }]);
  book.addWorksheet('Data').addRow([2]);
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const original = strFromU8(parts[sheetPath]);
  parts[sheetPath] = strToU8(original.replace('location="#Data!A1"', 'location="Data!A2"'));
  await assert.rejects(new Workbook().xlsx.load(zipSync(parts)));
  delete parts[rels];
  parts[sheetPath] = strToU8(
    original.replace(' r:id="rId1"', '').replace('location="#', 'location="'),
  );
  const bytes = zipSync(parts);
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet().getCell('A1').hyperlink, '#Data!A1');
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { hyperlinks: 'cache' });
  for await (const sheet of reader) {
    await sheet.read();
    if (sheet.id === 1) assert.equal(sheet.hyperlinks.A1.location, 'Data!A1');
  }
});
test('malformed internal destinations cannot introduce external references', () => {
  const cell = new Workbook().addWorksheet().getCell('B2');
  cell.value = 'original';
  for (const hyperlink of [
    '#',
    '#A0',
    '#XFE1',
    '#A1048577',
    '#R1C1',
    '#_xlnm.Print_Area',
    '#\\remote\\file',
    '#Data!Item.Price',
    '#' + 'a'.repeat(256),
    '#Sheet!A2:B1',
    "#'bad'name'!A1",
    '#[other.xlsx]Data!A1',
    '#file:///x!A1',
    '#javascript:alert(1)',
    '#Data!A1;foo',
    '#Data!A1\n',
  ]) {
    assert.throws(() => {
      cell.value = { text: 'x', hyperlink };
    });
    assert.equal(cell.value, 'original');
  }
});

test('workbook name hyperlinks can precede their definitions in document and streaming sheets', async () => {
  for (const book of [new Workbook(), new stream.xlsx.WorkbookWriter()]) {
    const sheet = book.addWorksheet('Index');
    const names = ['Item.Price', '東京_円', 'N'.repeat(255)];
    sheet.addRow(names.map((name) => ({ text: name, hyperlink: '#' + name }))).commit();
    const data = book.addWorksheet('Data');
    for (const [i, name] of names.entries()) {
      data.getCell(i + 1, 1).value = i;
      data.getCell(i + 1, 1).name = name;
    }
    const bytes = book.commit
      ? await book.commit().then(() => book.stream.read())
      : await book.xlsx.writeBuffer();
    const copy = await new Workbook().xlsx.load(bytes);
    for (const [i, name] of names.entries()) {
      assert.equal(copy.getWorksheet('Index').getCell(1, i + 1).hyperlink, '#' + name);
      assert.equal(copy.getWorksheet('Data').getCell(i + 1, 1).name, name);
    }
  }
});
