#!/usr/bin/env node
// Usage: node test/compare-worksheet-read.mjs /tmp/excelts-reference [--reference]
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

async function exercise(Source, inspectReference) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Rows');
  const stream = sheet.stream;
  const preamble = stream.read();
  assert.ok(Buffer.isBuffer(preamble));
  assert.match(preamble.toString(), /<worksheet/);
  const emptySized = stream.read(12);
  const emptyZero = stream.read(0);
  const emptyDefault = stream.read();
  assert.ok(Buffer.isBuffer(emptySized));
  assert.equal(emptySized.length, 0);
  assert.equal(emptyZero.length, 0);
  assert.equal(emptyDefault.length, 0);

  sheet.addRow(['alpha']).commit();
  const rowBytes = stream.toBuffer();
  const first = stream.read(8);
  const repeatedPartial = stream.read(8);
  const remainder = stream.read();
  assert.equal(first.length, 8);
  assert.equal(repeatedPartial.length, 8);
  assert.ok(remainder.length > 0);
  assert.deepEqual(first, rowBytes.subarray(0, 8));
  assert.deepEqual(remainder, rowBytes.subarray(16));
  if (inspectReference) {
    // ExcelJS loses the second slice despite ample bytes left in this block.
    assert.ok(rowBytes.length > 16);
    assert.ok(repeatedPartial.every((byte) => byte === 0));
  } else {
    assert.deepEqual(Buffer.concat([first, repeatedPartial, remainder]), rowBytes);
    assert.match(rowBytes.toString(), /alpha/);
  }

  stream.cork();
  for (let i = 0; i < 2300; i++) sheet.addRow([i, 'spill']).commit();
  const stored = stream.toBuffer();
  const corked = stream.read(65536);
  const corkedTail = stream.read();
  assert.equal(corked.length, stream.bufSize);
  assert.deepEqual(Buffer.concat([corked, corkedTail]), stored);
  assert.ok(corkedTail.length > 0);
  assert.ok(stored.includes('spill'));
  stream.uncork();
  const afterUncork = stream.read();
  assert.equal(afterUncork.length, 0);

  sheet.addRow(['before commit']).commit();
  const beforeCommit = stream.read(stream.bufSize);
  assert.ok(beforeCommit.toString().includes('before commit'));
  assert.deepEqual(stream.toBuffer(), Buffer.alloc(0));
  assert.deepEqual(stream.read(0), Buffer.alloc(0));
  assert.equal(stream.toBuffer(), null);
  await stream.write(' '.repeat(stream.bufSize));
  assert.equal(stream.read(stream.bufSize).length, stream.bufSize);
  assert.equal(stream.toBuffer(), null);
  await stream.write(' '.repeat(stream.bufSize + 2));
  assert.deepEqual(stream.read(0), Buffer.from('  '));
  sheet.commit();
  assert.equal(stream.read().length, 0);
  await writer.commit();
  const archive = writer.stream.read();
  assert.ok(archive);
  const parts = unzipSync(archive);
  const xml = strFromU8(parts['xl/worksheets/sheet1.xml']);
  if (inspectReference) {
    // Reading the preamble consumes it upstream. Verify the missing bytes in
    // the actual ZIP entry without asking a workbook loader to parse it.
    assert.doesNotMatch(xml, /<\?xml/);
    assert.ok(xml.trimStart().startsWith('</sheetData>'));
  } else {
    assert.match(xml, /<\?xml/);
    assert.equal(xml.match(/<row\b/g).length, 2302);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(archive);
      const loadedSheet = loaded.getWorksheet('Rows');
      assert.equal(loadedSheet.getCell('A1').value, 'alpha');
      for (let i = 0; i < 2300; i++) {
        assert.equal(loadedSheet.getCell('A' + (i + 2)).value, i);
        assert.equal(loadedSheet.getCell('B' + (i + 2)).value, 'spill');
      }
      assert.equal(loadedSheet.getCell('A2302').value, 'before commit');
    }
  }
}

await exercise(ExcelJS, true);
if (libraries.length > 1) await exercise(libraries[1], false);
console.log(`Checked worksheet stream reads across ${libraries.length} writer(s)`);
