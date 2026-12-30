#!/usr/bin/env node
// Usage: node test/compare-worksheet-destroy.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const turn = () => new Promise((resolveTurn) => setImmediate(resolveTurn));

async function check(Source, Readers) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Rows');
  const stream = sheet.stream;
  const events = [];
  const reason = new Error('observed');
  stream.on('error', (error) => events.push(error));
  stream.on('close', () => events.push('close'));
  stream.destroyed = true;
  assert.equal(stream.destroyed, false);

  const handled = new Error('handled');
  const callback = (error) => events.push(error);
  assert.equal(stream.destroy(handled, callback), stream);
  assert.equal(events[0], handled);
  assert.equal(stream.destroy(undefined, callback), stream);
  assert.equal(stream.destroy(), stream);
  assert.equal(stream.destroy(reason), stream);
  assert.deepEqual(events, [handled, null]);
  await turn();
  assert.equal(events[5], reason);
  assert.deepEqual(events, [handled, null, 'close', 'close', 'close', reason, 'close']);
  assert.equal(stream.destroyed, false);

  sheet.addRow(['after destroy']).commit();
  await writer.commit();
  const archive = writer.stream.read();
  assert.ok(archive);
  for (const Reader of Readers) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    assert.equal(loaded.getWorksheet('Rows').getCell('A1').value, 'after destroy');
  }

  assert.equal(events.length, 7);
  assert.equal(stream.destroy(), stream);
  assert.equal(stream.destroy(), stream);
  assert.equal(stream.destroyed, false);
  await turn();
  assert.deepEqual(events.slice(7), ['close', 'close']);
}

for (const Source of libraries) await check(Source, libraries);
console.log(`Checked worksheet stream destroy across ${libraries.length ** 2} transfers`);
