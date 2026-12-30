#!/usr/bin/env node
// Paired worksheet and byte checks for CSV workflows in the ExcelJS README.
// Usage: node test/compare-csv-examples.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable, Writable } from 'node:stream';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';

const refPath = process.argv[2];
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

async function probe(lib) {
  const result = {};
  const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-examples-'));
  try {
    const input = join(dir, 'input.csv');
    await writeFile(input, 'apple,5,true\n"李, Ada",8,false');
    const fileSheet = await new lib.Workbook().csv.readFile(input);
    result.defaultRead = [
      fileSheet.name,
      fileSheet.getRow(1).values.slice(1),
      fileSheet.getRow(2).values.slice(1),
    ];
    const streamSheet = await new lib.Workbook().csv.read(
      Readable.from(['"a,', 'b",0\r', '\nx,5']),
      { sheetName: 'Stream' },
    );
    result.streamRead = [
      streamSheet.name,
      streamSheet.getRow(1).values.slice(1),
      streamSheet.getRow(2).values.slice(1),
    ];
    await writeFile(input, '29/02/2024,31/02/2024');
    const dates = await new lib.Workbook().csv.readFile(input, { dateFormats: ['DD/MM/YYYY'] });
    result.dateRead = dates.getRow(1).values.slice(1);
    await writeFile(input, '"李"\t2024-03-01T00:00:00Z\t{"formula":"6*7","result":42}\t12.5');
    const mapped = await new lib.Workbook().csv.readFile(input, {
      parserOptions: { delimiter: '\t', quote: false },
      map(value, index) {
        if (index === 0) return value;
        if (index === 1) return new Date(value);
        if (index === 2) return JSON.parse(value);
        return Number.parseFloat(value);
      },
    });
    result.mappedRead = mapped.getRow(1).values.slice(1);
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
  defaultRead: ['sheet1', ['apple', 5, true], ['李, Ada', 8, false]],
  streamRead: ['Stream', ['a,b', 0], ['x', 5]],
  dateRead: [new Date(2024, 1, 29), '31/02/2024'],
  mappedRead: ['"李"', new Date('2024-03-01T00:00:00Z'), { formula: '6*7', result: 42 }, 12.5],
  defaultFile: Buffer.from('Name,Count\nalpha,3'),
  defaultBuffer: Buffer.from('Name,Count\nbeta,7'),
  namedSheetStream: Buffer.from('picked,11'),
  utcDateFile: Buffer.from('when\n04/06/2021 15:08:09'),
  mappedTabFile: Buffer.from('Label\tWhen\tFormula\tAmount\nentry "A"\t2022-03-05\t3\t19'),
};
assert.deepEqual(ref, expected, 'published CSV workflows');
const actual = await probe(await import('@thegu/excelts'));
assert.deepEqual(actual, ref);
console.log(
  'Matched all four CSV reading examples and five writing examples from the ExcelJS README',
);
