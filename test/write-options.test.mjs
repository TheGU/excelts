import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Writable } from 'node:stream';
import { Workbook } from '@thegu/excelts';
import { unzipSync, strFromU8 } from 'fflate';

function workbook() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Options');
  sheet.getCell('A1').value = 'shared text';
  sheet.getCell('A2').value = { richText: [{ text: 'rich ' }, { text: 'text' }] };
  sheet.getCell('A3').value = { text: 'link', hyperlink: 'https://example.com' };
  sheet.getCell('A4').value = new Date('2024-01-02T03:04:05Z');
  sheet.getCell('A4').numFmt = 'yyyy-mm-dd';
  sheet.getCell('A4').font = { bold: true };
  sheet.getCell('A5').value = '';
  sheet.getCell('A6').value = { formula: '"result"', result: 'result' };
  sheet.getCell('A1').numFmt = '@';
  sheet.getRow(1).font = { italic: true };
  return book;
}

test('per-write shared string and style options preserve values and defaults', async () => {
  const book = workbook();
  const files = unzipSync(
    await book.xlsx.writeBuffer({ useSharedStrings: false, useStyles: false }),
  );
  assert.equal(files['xl/sharedStrings.xml'], undefined);
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  assert.match(xml, /t="inlineStr"/);
  assert.equal(
    (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet().getCell('A1')
      .value,
    'shared text',
  );
  const copy = (
    await new Workbook().xlsx.load(
      await book.xlsx.writeBuffer({ useSharedStrings: false, useStyles: false }),
    )
  ).getWorksheet();
  assert.deepEqual(copy.getCell('A2').value, book.getWorksheet().getCell('A2').value);
  assert.equal(copy.getCell('A3').hyperlink, 'https://example.com');
  assert.equal(copy.getCell('A4').value.toISOString(), '2024-01-02T03:04:05.000Z');
  assert.deepEqual(copy.getCell('A4').font, { name: 'Calibri', size: 11 });
  assert.equal(copy.getCell('A4').numFmt, 'mm-dd-yy');
  assert.equal(copy.getCell('A1').numFmt, undefined);
  assert.equal(copy.getRow(1).font, undefined);
  assert.equal(copy.getCell('A5').value, '');
  assert.equal(copy.getCell('A6').result, 'result');
  for (const name of ['[Content_Types].xml', 'xl/_rels/workbook.xml.rels'])
    assert.doesNotMatch(strFromU8(files[name]), /sharedStrings/);
  const defaults = unzipSync(await book.xlsx.writeBuffer());
  assert.ok(defaults['xl/sharedStrings.xml']);
  assert.match(strFromU8(defaults['xl/worksheets/sheet1.xml']), /s="\d+"/);
});

test('compression options accept STORE and DEFLATE levels 0 through 9', async () => {
  const book = workbook();
  for (const compression of ['STORE', 'DEFLATE']) {
    for (let level = 0; level <= 9; level++) {
      const bytes = await book.xlsx.writeBuffer({
        zip: { compression, compressionOptions: { level } },
      });
      assert.equal(bytes[8], compression === 'STORE' || level === 0 ? 0 : 8);
      assert.equal(
        (await new Workbook().xlsx.load(bytes)).getWorksheet().getCell('A1').value,
        'shared text',
      );
    }
  }
  for (const options of [
    { useStyles: 1 },
    { useSharedStrings: null },
    { zip: { compressionOptions: { level: 1.5 } } },
    { zip: { compression: 'BAD' } },
    { zip: { compressionOptions: { level: 10 } } },
  ])
    await assert.rejects(book.xlsx.writeBuffer(options));
});

test('writeFile and writable sink forward write options and produce reloadable XLSX', async () => {
  const book = workbook();
  const dir = await mkdtemp(join(tmpdir(), 'excelts-write-options-'));
  try {
    const path = join(dir, 'out.xlsx');
    await book.xlsx.writeFile(path, { useSharedStrings: false });
    const fromFile = await readFile(path);
    assert.equal(unzipSync(fromFile)['xl/sharedStrings.xml'], undefined);
    const chunks = [];
    const sink = new Writable({
      write(chunk, _encoding, done) {
        chunks.push(chunk);
        done();
      },
    });
    await book.xlsx.write(sink, { useStyles: false });
    const restored = await new Workbook().xlsx.load(Buffer.concat(chunks));
    assert.equal(
      restored.getWorksheet().getCell('A4').value.toISOString(),
      '2024-01-02T03:04:05.000Z',
    );
    assert.deepEqual(restored.getWorksheet().getCell('A4').font, { name: 'Calibri', size: 11 });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
