#!/usr/bin/env node
// Usage: node test/compare-worksheet-encodings.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const text = '<row r="2"><c r="B2" t="inlineStr"><is><t>李 &amp; Ada</t></is></c></row>';
const bytes = Buffer.from(text, 'utf8');
const splitAt = bytes.indexOf(Buffer.from('李')) + 1;
const byteChunks = [bytes.subarray(0, splitAt), bytes.subarray(splitAt)];
const encodings = [
  ['base64', 'base64'],
  ['base64url', 'base64url'],
  ['hex', 'hex'],
  ['binary', 'binary'],
  ['latin1', 'latin1'],
  ['ascii', 'latin1'],
];
// Buffer.from(string, 'utf16le') packs code units into byte pairs. The
// bytes supplied to the XML reader must still represent UTF-8.
const even = bytes.length % 2 ? Buffer.from(text + ' ') : bytes;
const cases = [
  ...encodings.map(([encoding, conversion]) => ({
    name: `${encoding} split`,
    encoding,
    chunks: byteChunks.map((chunk) => chunk.toString(conversion)),
  })),
  ...['utf16le', 'UTF-16LE', 'ucs2', 'ucs-2'].map((encoding) => ({
    name: `${encoding} pairs`,
    encoding,
    chunks: [even.toString('utf16le')],
  })),
  ...['utf8', 'UTF-8'].map((encoding) => ({
    name: `${encoding} string`,
    encoding,
    chunks: [text],
  })),
];

for (const Source of libraries) {
  for (const testCase of cases) {
    const writer = new Source.stream.xlsx.WorkbookWriter({ useSharedStrings: true });
    const sheet = writer.addWorksheet('Rows');
    const events = [];
    sheet.stream.on('finish', () => events.push('finish'));
    sheet.stream.once('zipped', () => events.push('zipped'));
    sheet.addRow(['Start']).commit();
    const results = [];
    for (const chunk of testCase.chunks) {
      results.push(await sheet.stream.write(chunk, testCase.encoding));
    }
    assert.deepEqual(
      results,
      testCase.chunks.map(() => true),
      `${testCase.name} write results`,
    );
    sheet.commit();
    assert.deepEqual(events, ['zipped', 'finish'], `${testCase.name} events`);
    await writer.commit();
    const archive = writer.stream.read();
    assert.ok(archive, `${testCase.name} archive`);
    const files = unzipSync(archive);
    const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
    assert.match(xml, /<row r="1"/);
    assert.match(xml, /<row r="2"/);
    assert.match(xml + strFromU8(files['xl/sharedStrings.xml']), /李 &amp; Ada/);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(archive);
      assert.equal(loaded.getWorksheet('Rows').getCell('A1').value, 'Start', testCase.name);
      assert.equal(loaded.getWorksheet('Rows').getCell('B2').value, '李 & Ada', testCase.name);
    }
  }
}

console.log(
  `Checked ${cases.length} worksheet encoding cases across ${libraries.length} writer(s)`,
);
