#!/usr/bin/env node
// Usage: node test/compare-memory-zero-read.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const libraries = [ref('exceljs')];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const payload = 'memory zero read';

async function exercise(Source, compression, prefixSize) {
  const label = `${Source === libraries[0] ? 'ExcelJS' : 'ExcelTS'} ${compression}`;
  const writer = new Source.stream.xlsx.WorkbookWriter({
    useStyles: false,
    useSharedStrings: false,
    zip: compression === 'stored' ? { store: true } : {},
  });
  const sheet = writer.addWorksheet('Rows');
  for (let i = 1; i <= 5; i++) sheet.addRow([i, payload]).commit();
  await writer.commit();

  const stream = writer.stream;
  const snapshot = Buffer.from(stream.toBuffer());
  assert.ok(snapshot.length > 0, `${label}: pre-drain snapshot is nonempty`);
  const prefixBytes = prefixSize === 0 ? Buffer.alloc(0) : stream.read(prefixSize);
  assert.equal(prefixBytes.length, prefixSize, `${label}: prefix read length ${prefixSize}`);
  assert.ok(stream.toBuffer().equals(snapshot.subarray(prefixSize)), label);
  const zero = stream.read(0);
  const reconstructed = Buffer.concat([prefixBytes, zero]);
  assert.ok(reconstructed.equals(snapshot), label);
  assert.equal(stream.toBuffer(), null, label);
  assert.equal(stream.read().length, 0, label);
  assert.equal(stream.read(0).length, 0, label);
  assert.equal(stream.toBuffer(), null, label);

  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(reconstructed);
    assert.equal(loaded.getWorksheet('Rows').getCell('A5').value, 5, `${label}: reader row value`);
    assert.equal(
      loaded.getWorksheet('Rows').getCell('B5').value,
      payload,
      `${label}: reader payload`,
    );
  }
}

async function checkEmptySnapshots(Source) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const output = writer.stream;
  const block = 1024 * 1024;
  // Before startup writes its first ZIP entry, test exact byte counts.
  assert.equal(output.toBuffer(), null);
  for (const size of [block - 1, block, block + 1]) {
    output.write(Buffer.alloc(size, 7));
    const bytes = output.read(size);
    assert.equal(bytes.length, size);
    assert.equal(bytes.at(-1), 7);
    if (size === block) assert.equal(output.toBuffer(), null);
    else assert.deepEqual(output.toBuffer(), Buffer.alloc(0));
    assert.equal(output.read().length, 0);
    assert.equal(output.toBuffer(), null);
  }
  writer.addWorksheet('After').addRow([payload]).commit();
  await writer.commit();
  const copy = await new Source.Workbook().xlsx.load(output.read());
  assert.equal(copy.getWorksheet('After').getCell('A1').value, payload);
}

for (const Source of libraries) {
  await checkEmptySnapshots(Source);
  for (const compression of ['stored', 'compressed']) {
    for (const prefixSize of [0, 4]) await exercise(Source, compression, prefixSize);
  }
}
console.log(`Checked memory zero reads with ${libraries.length} writer(s)`);
