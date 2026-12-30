import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, unzipSync } from 'fflate';
import { report } from './fixture.mjs';

async function parts(book) {
  const archive = unzipSync(await book.xlsx.writeBuffer());
  return Object.fromEntries(
    Object.entries(archive).map(([name, bytes]) => [name, strFromU8(bytes)]),
  );
}

test('file and buffer exports agree and a second write reflects edits', async (t) => {
  const directory = await mkdtemp(join(tmpdir(), 'excelts-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const file = join(directory, 'test.xlsx');
  const book = report(Workbook);
  await book.xlsx.writeFile(file);
  assert.deepEqual(await readFile(file), await book.xlsx.writeBuffer());
  // The declared type promises an ArrayBuffer of exactly these bytes.
  for (const bytes of [await book.xlsx.writeBuffer(), await book.csv.writeBuffer()]) {
    assert.ok(bytes.buffer instanceof ArrayBuffer);
    assert.equal(bytes.byteLength, bytes.buffer.byteLength);
  }
  book.getWorksheet().getCell('B2').value = 'edited';
  const xml = (await parts(book))['xl/sharedStrings.xml'];
  assert.match(xml, /edited/);
  assert.doesNotMatch(xml, /Ada/);
});

test('shared strings deduplicate across sheets and preserve empty text', async () => {
  const data = await parts(report(Workbook));
  assert.match(data['xl/workbook.xml'], /R&amp;D &quot;Q4&quot;/);
  const strings = data['xl/sharedStrings.xml'];
  assert.match(strings, /count="8" uniqueCount="7"/);
  assert.match(strings, / Ada &amp; 李 &lt;3 /);
  assert.match(strings, /<t xml:space="preserve"><\/t>/);
  const sheet = data['xl/worksheets/sheet1.xml'];
  assert.match(sheet, /<c r="C3" t="s"><v>3<\/v><\/c>/);
  assert.doesNotMatch(sheet, /D3|<f>/);
  assert.match(sheet, /<c r="B3" t="b"><v>0<\/v><\/c>/);
  assert.match(sheet, /width="30"/);
  assert.match(data['xl/worksheets/sheet2.xml'], /<c r="A1" t="s"><v>1<\/v>/);
});

test('XML escapes distinguish literal OOXML sequences from encoded controls', async () => {
  const book = new Workbook();
  book.addWorksheet().addRow(['_x0041_\u0000\r\n&<>']);
  assert.match(
    (await parts(book))['xl/sharedStrings.xml'],
    /_x005F_x0041__x0000_&#13;\n&amp;&lt;&gt;/,
  );
});

test('exports need at least one sheet', async () => {
  const book = new Workbook();
  await assert.rejects(book.xlsx.writeBuffer(), /worksheet/);
  book.addWorksheet();
  assert.match((await parts(book))['xl/worksheets/sheet1.xml'], /<sheetData><\/sheetData>/);
});
