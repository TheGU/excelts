// Use an isolated reference installation. The published library has no Bluebird dependency.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import Excel from '@thegu/excelts';
const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated Bluebird installation prefix');
const provider = createRequire(resolve(prefix, 'package.json'))('bluebird');
const book = new Excel.Workbook();
book.addWorksheet('Input').addRow(['record', 42]);
Excel.config.setValue('promise', provider);
try {
  const writer = new Excel.stream.xlsx.WorkbookWriter();
  assert.ok(writer.promise instanceof provider);
  assert.deepEqual(await writer.promise, [undefined, undefined]);
  writer.addWorksheet().addRow(['ready']);
  await writer.commit();
  const output = book.xlsx.writeBuffer();
  assert.ok(output instanceof provider);
  const read = new Excel.Workbook().xlsx.load(await output);
  assert.ok(read instanceof provider);
  const csv = (await read).csv.writeBuffer();
  assert.ok(csv instanceof provider);
  assert.equal((await csv).toString('utf8'), 'record,42');
  const failure = book.xlsx.load(new Uint8Array());
  assert.ok(failure instanceof provider);
  await assert.rejects(failure);
} finally {
  Excel.config.setValue('promise', Promise);
}
assert.ok(book.csv.writeBuffer() instanceof Promise);
console.log('Promise provider passed with Bluebird ' + provider.version);
