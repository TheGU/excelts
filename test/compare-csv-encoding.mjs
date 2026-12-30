#!/usr/bin/env node
// Paired probes for CSV encoding and error behavior in ExcelJS and ExcelTS.
// Usage: node test/compare-csv-encoding.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Writable } from 'node:stream';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { mkdtemp, readFile, rm } from 'node:fs/promises';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const encodings = [undefined, 'utf-8', 'utf16le', 'latin1', 'bogus'];
const operations = ['writeBuffer', 'write', 'writeFile'];
const render = (value) => (Buffer.isBuffer(value) ? value : Buffer.from(value));

async function probe(lib) {
  const result = {};
  const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-encoding-'));
  try {
    for (const operation of operations) {
      for (const encoding of encodings) {
        for (const bom of [false, true]) {
          const key = `${operation}/${encoding ?? 'default'}/bom=${bom}`;
          const wb = new lib.Workbook();
          const ws = wb.addWorksheet('Data');
          ws.addRow(['café 雪', 'naïve']);
          const options = {
            ...(encoding === undefined ? {} : { encoding }),
            formatterOptions: { writeBOM: bom },
          };
          let started = false;
          try {
            let bytes;
            if (operation === 'writeBuffer') bytes = render(await wb.csv.writeBuffer(options));
            else if (operation === 'write') {
              const chunks = [];
              const sink = new Writable({
                write(chunk, _enc, done) {
                  chunks.push(Buffer.from(chunk));
                  done();
                },
              });
              await wb.csv.write(sink, options);
              bytes = Buffer.concat(chunks);
            } else {
              const path = join(dir, `${Object.keys(result).length}.csv`);
              const writing = wb.csv.writeFile(path, options);
              started = true;
              await writing;
              bytes = await readFile(path);
            }
            result[key] = bytes.toString('hex');
          } catch (error) {
            result[key] = { error: error.name, code: error.code, started };
          }
        }
      }
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
  return result;
}
const ref = await probe(ExcelJS);
for (const [key, value] of Object.entries(ref)) {
  const expected = key.startsWith('writeFile/bogus/')
    ? { error: 'TypeError', code: 'ERR_INVALID_ARG_VALUE', started: false }
    : Buffer.from((key.endsWith('true') ? '\ufeff' : '') + 'café 雪,naïve').toString('hex');
  assert.deepEqual(value, expected, key);
}
if (referenceOnly) console.log(ref);
else {
  const actual = await probe(await import('@thegu/excelts'));
  assert.deepEqual(actual, ref);
  console.log('ExcelJS and ExcelTS CSV bytes and encoding errors match in all 30 cases');
}
