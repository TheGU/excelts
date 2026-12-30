#!/usr/bin/env node
// Compare CSV mapper receivers, arguments and live row mutation.
// Usage: node test/compare-csv-mappers.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function probe() {
  const calls = [];
  const rowIds = new WeakMap();
  let captured = 0,
    nextRowId = 1;
  const options = {
    get map() {
      captured++;
      return function (value, index, row) {
        if (Array.isArray(row) && !rowIds.has(row)) rowIds.set(row, nextRowId++);
        calls.push({
          receiverIsUndefined: this === undefined,
          argCount: arguments.length,
          value,
          index,
          rowId: rowIds.get(row),
          rowSnapshot: Array.isArray(row) ? row.slice() : null,
        });
        if (index === 0 && value !== 'sparse' && Array.isArray(row)) {
          row[2] = 'changed';
          delete row[1];
          row.push('appended');
        }
        return value;
      };
    },
  };
  return {
    options,
    result() {
      assert.equal(captured, 1);
      assert(calls.every((call) => call.receiverIsUndefined && call.argCount === 3));
      assert.deepEqual(
        calls.map((call) => call.rowId),
        [1, 1, 2, 2],
      );
      return calls;
    },
  };
}

async function readProbe(Lib) {
  const mapper = probe();
  const book = new Lib.Workbook();
  const sheet = await book.csv.read(Readable.from(['a,b,', 'c\n', 'd,e,f']), mapper.options);
  return { calls: mapper.result(), rows: [sheet.getRow(1).values, sheet.getRow(2).values] };
}

async function writeProbe(Lib) {
  const mapper = probe();
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addRow(['first', 'removed', 'last']);
  sheet.addRow(['sparse', , 'tail']);
  const bytes = Buffer.from(await book.csv.writeBuffer(mapper.options));
  return { calls: mapper.result(), bytes };
}

for (const Lib of libraries) {
  const read = await readProbe(Lib);
  assert.deepEqual(read.rows, [
    [, 'a', , 'changed'],
    [, 'd', , 'changed'],
  ]);
  const write = await writeProbe(Lib);
  assert.deepEqual(write.bytes, Buffer.from('first,,changed\nsparse,,tail'));
  for (const [calls, values] of [
    [read.calls, ['a', 'changed', 'd', 'changed']],
    [write.calls, ['first', 'changed', 'sparse', 'tail']],
  ]) {
    assert.deepEqual(
      calls.map((c) => c.index),
      [0, 2, 0, 2],
    );
    assert.deepEqual(
      calls.map((c) => c.value),
      values,
    );
    assert.deepEqual(calls[1].rowSnapshot, [values[0], , 'changed', 'appended']);
  }
  assert.deepEqual(write.calls[2].rowSnapshot, ['sparse', , 'tail']);
}
console.log(
  `Verified CSV mapper capture, arguments, row edits and bytes across ${libraries.length} implementation(s)`,
);
