#!/usr/bin/env node
// Paired byte checks for the CSV writing workflows in the ExcelJS README.
// Usage: node test/compare-csv-examples.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Writable } from 'node:stream';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { mkdtemp, readFile, rm } from 'node:fs/promises';

const refPath = process.argv[2];
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

async function probe(lib) {
  const result = {};
  const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-examples-'));
  try {
    {
      const workbook = new lib.Workbook();
      const sheet = workbook.addWorksheet('Default');
      sheet.addRow(['Name', 'Count']);
      sheet.addRow(['alpha', 3]);
      const path = join(dir, 'default.csv');
      await workbook.csv.writeFile(path);
      result.defaultFile = await readFile(path);
    }
    {
      const workbook = new lib.Workbook();
      const sheet = workbook.addWorksheet('Buffer');
      sheet.addRow(['Name', 'Count']);
      sheet.addRow(['beta', 7]);
      result.defaultBuffer = Buffer.from(await workbook.csv.writeBuffer());
    }
    {
      const workbook = new lib.Workbook();
      workbook.addWorksheet('Skip').addRow(['wrong']);
      workbook.addWorksheet('Selected').addRow(['picked', 11]);
      const chunks = [];
      const stream = new Writable({
        write(chunk, _encoding, callback) {
          chunks.push(Buffer.from(chunk));
          callback();
        },
      });
      await workbook.csv.write(stream, { sheetName: 'Selected' });
      result.namedSheetStream = Buffer.concat(chunks);
    }
    {
      const workbook = new lib.Workbook();
      const sheet = workbook.addWorksheet('Dates');
      sheet.addRow(['when']);
      sheet.addRow([new Date('2021-06-04T15:08:09.000Z')]);
      const path = join(dir, 'dates.csv');
      await workbook.csv.writeFile(path, {
        dateFormat: 'DD/MM/YYYY HH:mm:ss',
        dateUTC: true,
      });
      result.utcDateFile = await readFile(path);
    }
    {
      const workbook = new lib.Workbook();
      workbook.addWorksheet('Other').addRow(['ignored']);
      const selected = workbook.addWorksheet('Mapped');
      selected.addRow(['Label', 'When', 'Formula', 'Amount']);
      selected.addRow([
        'entry "A"',
        new Date('2022-03-05T06:07:08.000Z'),
        { formula: '1+2', result: 3 },
        19,
      ]);
      const path = join(dir, 'mapped.csv');
      await workbook.csv.writeFile(path, {
        sheetId: selected.id,
        map(value, index) {
          if (index === 1 && value instanceof Date) return value.toISOString().slice(0, 10);
          if (index === 2 && typeof value === 'object') return value.result;
          return value;
        },
        formatterOptions: { delimiter: '\t', quote: false },
      });
      result.mappedTabFile = await readFile(path);
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
  return result;
}

const ref = await probe(ExcelJS);
const expected = {
  defaultFile: Buffer.from('Name,Count\nalpha,3'),
  defaultBuffer: Buffer.from('Name,Count\nbeta,7'),
  namedSheetStream: Buffer.from('picked,11'),
  utcDateFile: Buffer.from('when\n04/06/2021 15:08:09'),
  mappedTabFile: Buffer.from('Label\tWhen\tFormula\tAmount\nentry "A"\t2022-03-05\t3\t19'),
};
assert.deepEqual(ref, expected, 'published CSV writing workflows');
const actual = await probe(await import('excelts'));
assert.deepEqual(actual, ref);
console.log('ExcelJS and ExcelTS CSV README workflows match byte for byte in all five cases');
