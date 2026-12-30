// Compare unmatched streaming writer fields with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const streamFields = ['buffers', 'inPos', 'outPos', 'pipes'];
const styleFields = ['map', 'model', 'index', 'weakMap'];
async function verify(Writer, Readers, useStyles) {
  const writer = new Writer.stream.xlsx.WorkbookWriter({ useStyles });
  const sheet = writer.addWorksheet('Fields');
  const originals = new Map();
  function inspect(stage, workbookBuffers, sheetBuffers) {
    for (const [owner, handle, fields] of [
      ['writer.stream', writer.stream, streamFields],
      ['sheet.stream', sheet.stream, streamFields],
      ['styles', writer.styles, styleFields],
    ]) {
      for (const key of fields) {
        const path = `${owner}.${key}`;
        const label = `${stage} ${path}`;
        if (Writer !== ExcelJS || (!useStyles && (key === 'index' || key === 'weakMap'))) {
          assert.equal(key in handle, false, label);
          continue;
        }
        const descriptor = Object.getOwnPropertyDescriptor(handle, key);
        assert.ok(descriptor?.enumerable && descriptor.configurable && descriptor.writable, label);
        if (!originals.has(path)) originals.set(path, descriptor.value);
        assert.equal(descriptor.value, originals.get(path), label);
      }
    }
    if (Writer !== ExcelJS) return;
    // Measure while the lists are live. Commit drains the same worksheet array.
    for (const [stream, buffers, pipes] of [
      [writer.stream, workbookBuffers, 0],
      [sheet.stream, sheetBuffers, 1],
    ]) {
      assert.ok(Array.isArray(stream.buffers) && Array.isArray(stream.pipes));
      assert.deepEqual([stream.buffers.length, stream.pipes.length], [buffers, pipes], stage);
      assert.deepEqual([stream.inPos, stream.outPos], [0, 0], stage);
    }
    assert.ok(writer.styles.map.fonts);
    assert.equal(writer.styles.model.styles.length, useStyles && stage !== 'initial' ? 2 : 1);
    if (useStyles) {
      assert.ok(writer.styles.index.style);
      assert.ok(writer.styles.weakMap instanceof WeakMap);
    }
  }
  inspect('initial', 0, 1);
  const row = sheet.addRow([1.25, 'plain text']);
  row.getCell(1).numFmt = '0.00';
  row.commit();
  inspect('row', 0, 1);
  sheet.commit();
  inspect('sheet commit', 0, 0);
  await writer.commit();
  inspect('workbook commit', 1, 0);

  const snapshot = Buffer.from(writer.stream.toBuffer());
  const bytes = writer.stream.read();
  assert.ok(Buffer.isBuffer(bytes) && bytes.length > 0);
  assert.deepEqual(bytes, snapshot);
  const parts = unzipSync(bytes);
  assert.ok(parts['xl/workbook.xml'] && parts['xl/_rels/workbook.xml.rels']);
  const workbookXml = strFromU8(parts['xl/workbook.xml']);
  const rels = strFromU8(parts['xl/_rels/workbook.xml.rels']);
  const relationshipId = workbookXml.match(/name="Fields"[^>]*r:id="(rId\d+)"/)?.[1];
  assert.ok(relationshipId);
  assert.match(rels, new RegExp(`Id="${relationshipId}"[^>]*Target="worksheets/sheet1\\.xml"`));
  assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']), /1\.25/);
  if (useStyles) assert.match(strFromU8(parts['xl/styles.xml']), /numFmtId="2"/);
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.equal(copy.getWorksheet('Fields').getCell('A1').value, 1.25);
    assert.equal(copy.getWorksheet('Fields').getCell('B1').value, 'plain text');
    if (useStyles) assert.equal(copy.getWorksheet('Fields').getCell('A1').numFmt, '0.00');
  }
}

for (const Writer of libraries)
  for (const useStyles of [false, true]) {
    await verify(Writer, libraries, useStyles);
  }
console.log(`Compared unmatched writer fields across ${2 * libraries.length ** 2} XLSX transfers`);
