import assert from 'node:assert/strict';
import test from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const writer = (useSharedStrings = false) =>
  new stream.xlsx.WorkbookWriter({ useStyles: true, useSharedStrings });
const registered = { numFmt: '0.00', font: { bold: true } };

test('worksheet fragments resolve live shared strings and styles without re-registering them', async () => {
  for (const useSharedStrings of [false, true]) {
    const book = writer(useSharedStrings);
    const sheet = book.addWorksheet('Log');
    sheet.addRow([1]).commit();
    const strings = book.sharedStrings;
    const initial = strings.add('first');
    const label = strings.add('Registered');
    const style = book.styles.addStyleModel(registered);
    await sheet.stream.write(
      '<row r="2" s="' + style + '" customFormat="1"><c r="A2" t="s"><v>' + label,
    );
    await sheet.stream.write(
      '</v></c><c r="B2" s="' +
        style +
        '"><v>4.5</v></c><c r="C2" t="s"><v>' +
        initial +
        '</v></c></row>',
    );
    assert.equal(strings.totalRefs, 2);
    assert.equal(sheet.findRow(2), undefined);
    await book.commit();
    const bytes = book.stream.read();
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.match(xml, /<c r="A2"[^>]* t="s"><v>1<\/v>/);
    assert.equal(strings.totalRefs, 2);
    const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.equal(copy.getCell('A2').value, 'Registered');
    assert.equal(copy.getCell('B2').numFmt, '0.00');
    assert.equal(copy.getCell('B2').font.bold, true);
    assert.equal(copy.getRow(2).numFmt, '0.00');
    assert.equal(copy.getCell('C2').value, 'first');
  }
});

test('late registrations, rich labels, date formats and inline text can share a fragment', async () => {
  const book = writer();
  const sheet = book.addWorksheet();
  sheet.addRow([1]).commit();
  await sheet.stream.write('<row r="2">');
  const id = book.sharedStrings.add({ richText: [{ text: 'Blue', font: { italic: true } }] });
  const style = book.styles.addStyleModel({ numFmt: 'yyyy-mm-dd' });
  await sheet.stream.write(
    '<c r="A2" t="s"><v>' +
      id +
      '</v></c><c r="B2" s="' +
      style +
      '"><v>45292</v></c><c r="C2" t="inlineStr"><is><t>Other</t></is></c></row>',
  );
  await book.commit();
  const copy = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(copy.getCell('A2').value.richText[0].font.italic, true);
  assert.equal(copy.getCell('B2').value.toISOString(), '2024-01-01T00:00:00.000Z');
  assert.equal(copy.getCell('C2').value, 'Other');
  assert.equal(book.sharedStrings.totalRefs, 1);
});

test('invalid references reject before the writer publishes any bytes', async () => {
  for (const fragment of [
    '<row r="2"><c r="A2" t="s"><v>1</v></c></row>',
    '<row r="2"><c r="A2" t="s"><v>-1</v></c></row>',
    '<row r="2"><c r="A2" t="s"><f>A1</f><v>0</v></c></row>',
    '<row r="2"><c r="A2" t="s"><v>0<extra/></v></c></row>',
    '<row r="2"><c r="A2" t="s">unexpected<v>0</v></c></row>',
    '<row r="2" s="2"/>',
    '<row r="2"><c r="A2" s="2"><v>3</v></c></row>',
  ]) {
    const book = writer(true);
    const sheet = book.addWorksheet();
    book.sharedStrings.add('Only');
    book.styles.addStyleModel(registered);
    await assert.rejects(sheet.stream.write(fragment), { code: 'DATA' });
    await assert.rejects(book.commit());
    assert.equal(book.zip.pointer(), 0);
  }
});

test('an ordinary row cannot borrow a fragment’s shared string table', async () => {
  const book = writer(true);
  const sheet = book.addWorksheet();
  book.sharedStrings.add('Registered');
  sheet.addRow([{ sharedString: 0 }]);
  await assert.rejects(sheet.stream.write('<row r="2"><c r="A2" t="s"><v>0</v></c></row>'));
  await assert.rejects(book.commit());
  const ordinary = new Workbook();
  ordinary.addWorksheet().addRow([{ sharedString: 0 }]);
  await assert.rejects(ordinary.xlsx.writeBuffer(), /Resolve shared string/);
});

test('a pending ordinary string cannot satisfy an unknown fragment index', async () => {
  const book = writer(true);
  const sheet = book.addWorksheet();
  sheet.addRow(['not registered yet']);
  await assert.rejects(sheet.stream.write('<row r="2"><c r="A2" t="s"><v>0</v></c></row>'), {
    code: 'DATA',
  });
  await assert.rejects(book.commit(), { code: 'DATA' });
  assert.equal(book.zip.pointer(), 0);
});
