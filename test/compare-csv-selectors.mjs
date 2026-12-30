#!/usr/bin/env node
// Compare CSV export worksheet selectors with ExcelJS 4.4.0.
// Usage: node test/compare-csv-selectors.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Writable } from 'node:stream';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');

function create(Lib) {
  const workbook = new Lib.Workbook();
  const removed = workbook.addWorksheet('Removed');
  const alpha = workbook.addWorksheet('Alpha');
  const beta = workbook.addWorksheet('Beta');
  removed.addRow(['removed']);
  alpha.addRow(['alpha']);
  beta.addRow(['beta']);
  workbook.removeWorksheet(removed.id);
  const reused = workbook.addWorksheet('Reused');
  reused.addRow(['reused']);
  // IDs are 2, 3, 1 while visible order is Beta, Reused, Alpha.
  beta.orderNo = 0;
  reused.orderNo = 1;
  alpha.orderNo = 2;
  assert.deepEqual(
    workbook.worksheets.map((sheet) => [sheet.name, sheet.id]),
    [
      ['Beta', 3],
      ['Reused', 1],
      ['Alpha', 2],
    ],
  );
  return workbook;
}

const cases = [
  ['default', {}, 'reused'],
  ['exact', { sheetName: 'Alpha' }, 'alpha'],
  ['ID only', { sheetId: 2 }, 'alpha'],
  ['empty', { sheetName: '' }, 'reused'],
  ['empty with ID', { sheetName: '', sheetId: 3 }, 'beta'],
  ['empty with unknown ID', { sheetName: '', sheetId: 9 }, ''],
  ['missing', { sheetName: 'Missing', sheetId: 2 }, ''],
  ['different case', { sheetName: 'beta', sheetId: 3 }, ''],
  ['conflicting', { sheetName: 'Alpha', sheetId: 3 }, 'alpha'],
];

async function capture(Lib, method, options, dir, index) {
  const workbook = create(Lib);
  if (method === 'buffer') return Buffer.from(await workbook.csv.writeBuffer(options));
  if (method === 'stream') {
    const chunks = [];
    const stream = new Writable({
      write(chunk, _encoding, done) {
        chunks.push(Buffer.from(chunk));
        done();
      },
    });
    await workbook.csv.write(stream, options);
    return Buffer.concat(chunks);
  }
  const path = join(dir, `${index}.csv`);
  await workbook.csv.writeFile(path, options);
  return readFile(path);
}

const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-selectors-'));
try {
  for (const [name, options, text] of cases) {
    for (const method of ['buffer', 'stream', 'file']) {
      const expected = await capture(ExcelJS, method, options, dir, 'reference');
      assert.deepEqual(expected, Buffer.from(text), `ExcelJS ${name}/${method}`);
      if (ExcelTS) {
        const actual = await capture(ExcelTS, method, options, dir, 'candidate');
        assert.deepEqual(actual, expected, `ExcelTS ${name}/${method}`);
      }
    }
  }
  console.log(`Verified ${cases.length} CSV selector cases across buffer, stream and file exports`);
} finally {
  await rm(dir, { recursive: true, force: true });
}
