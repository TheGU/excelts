import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libs = [
  ['ExcelJS', ExcelJS],
  ['ExcelTS', ExcelTS],
];
const cases = [
  { zlib: { chunkSize: 2048, memLevel: 5, windowBits: 13, strategy: 1, level: 3 } },
  { zlib: { strategy: 2 } },
  { zlib: { flush: 2, finishFlush: 4 } },
  { zlib: { strategy: 4 }, forceZip64: true },
];
let transfers = 0;

async function output(lib, options) {
  const writer = new lib.stream.xlsx.WorkbookWriter({ zip: structuredClone(options) });
  const sheet = writer.addWorksheet('Transfer');
  sheet.addRow([11, { formula: 'A1+1', result: 12 }]).commit();
  sheet.addRow([21, { formula: 'A2+1', result: 22 }]).commit();
  sheet.commit();
  await writer.commit();
  return writer.stream.read();
}

for (const [writerName, writerLib] of libs) {
  for (const options of cases) {
    const bytes = await output(writerLib, options);
    const label = writerName + ' ' + JSON.stringify(options);
    assert.equal(bytes.readUInt16LE(8), 8, label);
    assert.ok(unzipSync(bytes)['xl/workbook.xml'], label);
    assert.equal(bytes.readUInt32LE(bytes.length - 42) === 0x07064b50, !!options.forceZip64, label);
    for (const [readerName, readerLib] of libs) {
      const restored = await new readerLib.Workbook().xlsx.load(bytes);
      const sheet = restored.getWorksheet('Transfer');
      assert.deepEqual(
        sheet.getRow(1).values.slice(1),
        [11, { formula: 'A1+1', result: 12 }],
        `${readerName} values/formula from ${label}`,
      );
      assert.deepEqual(
        sheet.getRow(2).values.slice(1),
        [21, { formula: 'A2+1', result: 22 }],
        `${readerName} values/formula from ${label}`,
      );
      transfers++;
    }
  }
}
assert.equal(transfers, cases.length * libs.length ** 2);
console.log(
  `Verified ${cases.length} streaming zlib configurations, ZIP64 and ${transfers} writer-reader transfers`,
);
