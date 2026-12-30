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

async function output(lib, forceZip64, mode) {
  const zip = { ...mode, comment: 'pilot' };
  if (forceZip64) zip.forceZip64 = true;
  const writer = new lib.stream.xlsx.WorkbookWriter({ zip });
  const sheet = writer.addWorksheet('Transfer');
  sheet.addRow(['A value', 42]).commit();
  sheet.addRow(['Second', 84]).commit();
  sheet.commit();
  await writer.commit();
  return writer.stream.read();
}

for (const [writerName, writerLib] of libs) {
  for (const forceZip64 of [false, true]) {
    for (const mode of [
      {},
      { store: true },
      { zlib: { level: 0 } },
      { store: true, zlib: { level: 0 } },
    ]) {
      const store = mode.store || (!forceZip64 && mode.zlib?.level === 0);
      const bytes = await output(writerLib, forceZip64, mode);
      assert.ok(bytes, `${writerName} returned ZIP bytes`);
      // Follow the directory offsets. Signature-like bytes may occur inside compressed data.
      const end = bytes.length - 22 - Buffer.byteLength('pilot');
      assert.equal(bytes.readUInt32LE(end), 0x06054b50);
      assert.equal(bytes.readUInt16LE(end + 20), 5);
      assert.equal(bytes.toString('utf8', end + 22), 'pilot');
      assert.equal(bytes.readUInt32LE(end - 20) === 0x07064b50, forceZip64);
      const footer = forceZip64 ? Number(bytes.readBigUInt64LE(end - 12)) : end;
      if (forceZip64) assert.equal(bytes.readUInt32LE(footer), 0x06064b50);
      let offset = forceZip64
        ? Number(bytes.readBigUInt64LE(footer + 48))
        : bytes.readUInt32LE(end + 16);
      assert.ok(offset < footer);
      while (offset < footer) {
        assert.equal(bytes.readUInt32LE(offset), 0x02014b50);
        assert.equal(bytes.readUInt16LE(offset + 10), store ? 0 : 8, writerName);
        offset +=
          46 +
          bytes.readUInt16LE(offset + 28) +
          bytes.readUInt16LE(offset + 30) +
          bytes.readUInt16LE(offset + 32);
      }
      assert.equal(offset, footer);
      assert.ok(unzipSync(bytes)['xl/workbook.xml']);
      for (const [readerName, readerLib] of libs) {
        const restored = await new readerLib.Workbook().xlsx.load(bytes);
        assert.deepEqual(
          restored.getWorksheet('Transfer').getRow(1).values.slice(1),
          ['A value', 42],
          `${readerName} row 1`,
        );
        assert.deepEqual(
          restored.getWorksheet('Transfer').getRow(2).values.slice(1),
          ['Second', 84],
          `${readerName} row 2`,
        );
      }
    }
  }
}
console.log(
  'Verified classic and forced ZIP64 streaming output, STORE/DEFLATE, comments and document reader transfers',
);
