#!/usr/bin/env node
// Usage: node test/compare-stream-operations.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';

const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const operations = {
  push: (stream) => stream.push(Buffer.from('a')),
  unshift: (stream) => stream.unshift(Buffer.from('a')),
  wrap: (stream) => stream.wrap(Readable.from([])),
  setDefaultEncoding: (stream) => stream.setDefaultEncoding('utf8'),
};

let transfers = 0;
async function check(Source, Readers, operationName, targetName, completed) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Rows');
  const value = `${operationName}:${targetName}:${completed}`;
  if (completed) {
    sheet.addRow([value]).commit();
    await writer.commit();
  }
  const stream = targetName === 'writer' ? writer.stream : sheet.stream;
  const available = typeof stream[operationName] === 'function';
  let result;
  let error;
  if (available) {
    try {
      result = operations[operationName](stream);
    } catch (caught) {
      error = caught;
    }
  }

  if (Source === ExcelJS) {
    assert.equal(available, true, `${targetName}.${operationName} exists in ExcelJS`);
    if (operationName === 'unshift' || operationName === 'wrap') {
      assert.ok(error instanceof Error);
      assert.equal(error.message, 'Not Implemented');
    } else {
      assert.ok(error instanceof TypeError);
    }
  } else if (targetName === 'writer' && operationName === 'setDefaultEncoding') {
    assert.equal(available, true);
    assert.equal(error, undefined);
    assert.equal(result, stream);
  } else {
    assert.equal(available, false, `${targetName}.${operationName} remains absent in ExcelTS`);
  }

  if (!completed) {
    sheet.addRow([value]).commit();
    await writer.commit();
  }
  const archive = writer.stream.read();
  assert.ok(archive);
  for (const Reader of Readers) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    assert.equal(loaded.getWorksheet('Rows').getCell('A1').value, value);
    transfers++;
  }
}

for (const Source of libraries) {
  for (const operationName of Object.keys(operations)) {
    for (const targetName of ['writer', 'sheet']) {
      await check(Source, libraries, operationName, targetName, false);
      await check(Source, libraries, operationName, targetName, true);
    }
  }
}

console.log(
  `Checked four stream operations on fresh and completed writer and worksheet streams across ${transfers} transfers`,
);
