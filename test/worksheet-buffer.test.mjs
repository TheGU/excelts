import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

function fixture() {
  const book = new stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Rows', { views: [{ showGridLines: false }] });
  return { book, sheet, input: sheet.stream };
}

test('worksheet snapshots expose opening settings, captured columns and committed rows exactly once', async () => {
  const { book, sheet, input } = fixture();
  assert.equal(input.bufSize, 65536);
  assert.equal(input.batch, true);
  const start = input.toBuffer();
  assert.ok(Buffer.isBuffer(start));
  assert.match(start.toString(), /<sheetView .*showGridLines="0"/);
  assert.doesNotMatch(start.toString(), /<dimension|<cols|<sheetData>/);
  sheet.getColumn(1).width = 24;
  const row = sheet.addRow(['A&B']);
  assert.deepEqual(input.toBuffer(), start);
  row.commit();
  const copy = input.toBuffer();
  assert.deepEqual(copy.subarray(0, start.length), start);
  assert.match(copy.toString(), /<col .*width="24".*<sheetData><row r="1".*A&amp;B/);
  sheet.getColumn(1).width = 32;
  copy.fill(0);
  assert.match(input.toBuffer().toString(), /width="24"/);
  input.on('zipped', () => assert.equal(input.toBuffer(), null));
  sheet.commit();
  assert.equal(input.toBuffer(), null);
  await book.commit();
  const loaded = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(loaded.getCell('A1').value, 'A&B');
  assert.equal(loaded.getColumn(1).width, 24);
});

test('a split UTF-8 fragment is visible byte for byte, including across uncork', async () => {
  const { book, sheet, input } = fixture();
  sheet.addRow([1]).commit();
  const row = Buffer.from('<row r="2"><c r="A2" t="inlineStr"><is><t>李&amp;🌍</t></is></c></row>');
  const n = row.indexOf('李') + 1;
  const first = Buffer.from(row.subarray(0, n));
  const prefix = input.toBuffer();
  await input.write(first);
  first.fill(0);
  assert.deepEqual(input.toBuffer(), Buffer.concat([prefix, row.subarray(0, n)]));
  input.uncork();
  assert.equal(input.toBuffer(), null);
  await input.write(row.subarray(n).toString('hex'), 'hex');
  assert.deepEqual(input.toBuffer(), row.subarray(n));
  await book.commit();
  assert.equal(input.toBuffer(), null);
  assert.equal(
    (await new Workbook().xlsx.load(book.stream.read())).getWorksheet().getCell('A2').value,
    '李&🌍',
  );
});

test('a split write stays contiguous when it flushes earlier uncommitted rows', async () => {
  const { book, sheet, input } = fixture();
  sheet.addRow(['pending']);
  const row = '<row r="2"><c r="A2"><v>42</v></c></row>';
  await input.write(row.slice(0, 12));
  await input.write(row.slice(12));
  const xml = input.toBuffer().toString();
  assert.ok(xml.includes(row));
  assert.match(xml, /<sheetData><row r="1".*pending/);
  assert.equal(xml.match(/<row /g).length, 2);
  await book.commit();
  const loaded = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(loaded.getCell('A1').value, 'pending');
  assert.equal(loaded.getCell('A2').value, 42);
});

test('invalid or cancelled worksheet streams discard pending and spilled observations', async () => {
  for (const action of ['abort', 'remove', 'invalid']) {
    const { book, sheet, input } = fixture();
    input.cork();
    for (let i = 0; i < 80; i++) sheet.addRow(['x'.repeat(1024)]).commit();
    await input.write('<row r="81">');
    assert.ok(input.toBuffer().length > input.bufSize);
    if (action === 'abort') book.abort();
    if (action === 'remove') book.removeWorksheet(sheet.id);
    if (action === 'invalid') await assert.rejects(input.write('</bad>'));
    assert.equal(input.toBuffer(), null);
    if (action === 'remove') book.abort();
    await assert.rejects(book.commit());
  }
});

test('sized worksheet reads consume only observations and validate before advancing', async () => {
  const { book, sheet, input } = fixture();
  const start = input.toBuffer();
  for (const size of [-1, 1.5, '2', NaN, Infinity, Number.MAX_SAFE_INTEGER + 1]) {
    assert.throws(() => input.read(size), RangeError);
  }
  assert.deepEqual(input.read(5), start.subarray(0, 5));
  assert.deepEqual(input.read(5), start.subarray(5, 10));
  assert.deepEqual(input.toBuffer(), start.subarray(10));
  assert.deepEqual(input.read(), start.subarray(10));
  assert.equal(input.toBuffer(), null);
  sheet.addRow(['ordinary']).commit();
  input.read(0).fill(0);
  const raw = Buffer.from('<row r="2"><c r="A2" t="inlineStr"><is><t>🌍</t></is></c></row>');
  const split = raw.indexOf('🌍') + 1;
  await input.write(raw.subarray(0, split));
  assert.deepEqual(input.read(), raw.subarray(0, split));
  await input.write(raw.subarray(split));
  assert.deepEqual(input.read(65536), raw.subarray(split));
  assert.deepEqual(input.toBuffer(), Buffer.alloc(0));
  await book.commit();
  assert.equal(input.toBuffer(), null);
  assert.deepEqual(input.read(), Buffer.alloc(0));
  const loaded = (await new Workbook().xlsx.load(book.stream.read())).getWorksheet();
  assert.equal(loaded.getCell('A1').value, 'ordinary');
  assert.equal(loaded.getCell('A2').value, '🌍');
});
