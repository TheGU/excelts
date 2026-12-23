#!/usr/bin/env node
// Compare byte inputs and image model copies in isolated browser realms.
// Usage: node test/compare-realm-bytes.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { browserScript } from './browser-vm.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
assert.deepEqual(
  process.argv.slice(3).filter((arg) => arg !== '--reference'),
  [],
  'Only --reference is supported',
);
const referenceOnly = process.argv.includes('--reference');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const libraries = [browserScript(requireRef.resolve('exceljs/dist/exceljs.js'), 'ExcelJS')];
if (!referenceOnly) libraries.push(browserScript(resolve('dist/excelts.js'), 'ExcelTS'));

const gif = Buffer.from('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==', 'base64');
const reference = libraries[0];
function hostView(input) {
  const values = new Uint8Array(input);
  const storage = new Uint8Array(values.length + 9).fill(255);
  storage.set(values, 4);
  return storage.subarray(4, -5);
}
function check(book, images) {
  const sheet = book.getWorksheet('Bytes');
  assert.equal(sheet.getCell('A1').value, 'cross realm bytes');
  const placements = sheet.getImages();
  assert.equal(placements.length, images ? 1 : 0);
  if (images) assert.deepEqual(Buffer.from(book.getImage(placements[0].imageId).buffer), gif);
}
function load(reader, input) {
  return new reader.api.Workbook().xlsx.load(input);
}
let transfers = 0,
  secondReads = 0,
  copies = 0,
  refusals = 0;
for (const writer of libraries)
  for (const images of [false, true]) {
    const source = new writer.api.Workbook();
    const sheet = source.addWorksheet('Bytes');
    sheet.getCell('A1').value = 'cross realm bytes';
    if (images) {
      const id = source.addImage({ extension: 'gif', buffer: new writer.Bytes(gif) });
      sheet.addImage(id, 'A1:B2');
    }
    const clone = new writer.api.Workbook();
    clone.model = structuredClone(source.model);
    check(clone, images);
    copies++;
    // ExcelJS retains foreign media in the model. JSZip needs local views
    // on export, so rewrap its media explicitly before testing the readers.
    if (images && writer === reference) {
      const image = clone.getImage(0);
      assert.equal(image.buffer instanceof writer.Bytes, false);
      image.buffer = new writer.Bytes(image.buffer);
    }
    const view = hostView(await clone.xlsx.writeBuffer());
    for (const input of [view, view.slice().buffer]) {
      for (const reader of libraries) {
        let loaded;
        if (reader === reference) {
          await assert.rejects(load(reader, input), /Can't read the data of 'the loaded zip file'/);
          refusals++;
          loaded = await load(reader, new reader.Bytes(input));
        } else {
          loaded = await load(reader, input);
        }
        check(loaded, images);
        transfers++;
        const second = await loaded.xlsx.writeBuffer();
        for (const next of libraries) {
          check(await load(next, new next.Bytes(second)), images);
          secondReads++;
        }
      }
    }
  }
console.log(
  `Verified ${copies} browser model copies, ${transfers} XLSX transfers, ${secondReads} second reads and ${refusals} ExcelJS foreign input rejections.`,
);
