import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from 'excelts';
import { unzipSync, strFromU8 } from 'fflate';

const writer = () => new stream.xlsx.WorkbookWriter({ useSharedStrings: true });
const row = '<row r="2"><c r="B2" t="inlineStr"><is><t>李 &amp; Ada</t></is></c></row>';
test('sheet streams commit complete XML rows in sequence with ordinary rows', async () => {
  const book = writer();
  const sheet = book.addWorksheet('Mixed');
  assert.equal(Object.isFrozen(sheet), true);
  const plain = new Workbook().addWorksheet();
  assert.equal(Object.isFrozen(plain), true);
  assert.equal('stream' in plain, false);
  const input = sheet.stream;
  assert.equal(input, book.getWorksheet(1).stream);
  assert.equal(input.paused, true);
  input.resume();
  assert.equal(input.isPaused(), false);
  input.pause();
  assert.equal(input.isPaused(), true);
  const events = [];
  input.once('zipped', () => events.push('zipped'));
  const removed = () => events.push('removed');
  input.on('finish', removed).removeListener('finish', removed);
  input.on('finish', () => events.push('finish'));
  sheet.addRow(['Start']).commit();
  assert.equal(await input.write(Buffer.from(row)), true);
  assert.equal(sheet.findRow(2), undefined);
  sheet.addRow(['Third']).commit();
  await input.write(
    '<row r="4"><c r="A4"><v>9</v></c></row><row r="5"><c r="A5"><f>A4*2</f><v>18</v></c></row>',
  );
  assert.deepEqual(events, []);
  sheet.commit();
  sheet.commit();
  assert.deepEqual(events, ['zipped', 'finish']);
  await assert.rejects(input.write(row), /closed/);
  await book.commit();
  const bytes = book.stream.read();
  const parts = unzipSync(bytes);
  assert.match(strFromU8(parts['xl/sharedStrings.xml']), /李 &amp; Ada/);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet(1);
  assert.equal(copy.getCell('B2').value, '李 & Ada');
  assert.equal(copy.getCell('A3').value, 'Third');
  assert.equal(copy.getCell('A4').value, 9);
  assert.deepEqual(copy.getCell('A5').value, { formula: 'A4*2', result: 18 });
});
test('ending a sheet stream closes its rows and workbook commit finishes other sheets', async () => {
  const book = writer();
  const first = book.addWorksheet('First'),
    second = book.addWorksheet('Last');
  const events = [];
  first.stream.once('finish', () => events.push('First'));
  second.stream.once('finish', () => events.push('Last'));
  first.stream.end(row);
  assert.throws(() => first.addRow([1]));
  assert.deepEqual(events, ['First']);
  await book.commit();
  assert.deepEqual(events, ['First', 'Last']);
});
test('unsupported worksheet fragments abort the writer before publication', async () => {
  for (const chunk of [
    '<row r="1"/>',
    '<row r="2">',
    '<sheetData/>',
    '<row r="2"><c r="D2" t="s"><v>0</v></c></row>',
    '<row r="2"><c r="A4"/></row>',
    Buffer.from([255]),
    '<row r="2"><drawing/></row>',
  ]) {
    const book = writer();
    const sheet = book.addWorksheet();
    sheet.addRow([1]).commit();
    await assert.rejects(sheet.stream.write(chunk));
    await assert.rejects(book.commit());
    assert.throws(() => sheet.addRow([2]));
  }
});
test('removed or aborted worksheet streams stay closed', async () => {
  const book = writer();
  const first = book.addWorksheet();
  book.removeWorksheet(first.id);
  await assert.rejects(first.stream.write(row), /closed/);
  const second = book.addWorksheet();
  book.abort();
  await assert.rejects(second.stream.write(row), /closed/);
});

test('late XML failures after disk spill cancel the entire export', async () => {
  const book = new stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet();
  const events = [];
  sheet.stream.on('finish', () => events.push('finish'));
  for (let i = 0; i < 100; i++) sheet.addRow(['x'.repeat(1024)]).commit();
  const bytes = new TextEncoder().encode('<row r="101"><c r="A101"><v>3</v></c></row><bad/>');
  await assert.rejects(sheet.stream.write(bytes.buffer), { code: 'UNSUPPORTED' });
  await assert.rejects(book.commit(), { code: 'UNSUPPORTED' });
  assert.deepEqual(events, []);
});
