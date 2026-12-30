import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { Writable } from 'node:stream';
import { finished } from 'node:stream/promises';
import { unzipSync } from 'fflate';
import * as ExcelTS from '@thegu/excelts';
import { writeRows } from './writer-examples.mjs';
if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libs = [ExcelJS, ExcelTS];
const dir = await mkdtemp(join(tmpdir(), 'excelts-writer-'));
async function example(lib, mode) {
  const filename = join(dir, 'streamed-workbook.xlsx');
  const options = { useStyles: true, useSharedStrings: true };
  if (mode === 'file') options.filename = filename;
  const writer = new lib.stream.xlsx.WorkbookWriter(options);
  writeRows(writer);
  const chunks = [];
  const sink = new Writable({
    write(chunk, encoding, done) {
      chunks.push(chunk);
      done();
    },
  });
  if (mode === 'before') writer.stream.pipe(sink);
  await writer.commit();
  if (mode === 'file') return readFile(filename);
  if (mode === 'read') return writer.stream.read();
  if (mode === 'after') writer.stream.pipe(sink);
  await finished(sink, { cleanup: true, signal: AbortSignal.timeout(5000) });
  return Buffer.concat(chunks);
}
try {
  for (const lib of libs) {
    for (const mode of ['file', 'read', 'before', 'after']) {
      const bytes = await example(lib, mode);
      const parts = unzipSync(bytes);
      assert.ok(parts['xl/sharedStrings.xml']);
      for (const reader of libs) {
        const restored = await new reader.Workbook().xlsx.load(bytes);
        const rows = restored.getWorksheet('Rows');
        for (let i = 1; i <= 3; i++) {
          assert.deepEqual(rows.getRow(i).values.slice(1), [i, 'Repeated', 'Detail ' + i]);
          assert.equal(rows.getCell('B' + i).font.bold, true);
        }
        const merged = restored.getWorksheet('Merged');
        assert.equal(merged.getCell('B2').master.address, 'A1');
        assert.equal(merged.getCell('B2').value, 'I am merged');
        assert.equal(merged.getCell('C1').value, 'I am not');
        assert.equal(merged.getCell('C2').value, 'Neither am I');
        assert.equal(restored.getWorksheet('Pending').getCell('A1').value, 'Last');
      }
    }
  }
} finally {
  await rm(dir, { recursive: true, force: true });
}
console.log(
  'Verified five streaming writer examples, memory reads and early and late pipes in 16 transfers',
);
