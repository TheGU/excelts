#!/usr/bin/env node
// Compare imported custom VML note positions across ExcelJS and ExcelTS.
// Usage: node test/compare-note-positions.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const anchor = '1, 34, 2, 9, 4, 51, 8, 4';

function note() {
  return {
    texts: [
      { text: 'Position ', font: { bold: true, color: { argb: 'FF118855' } } },
      { text: 'check', font: { italic: true, color: { argb: 'FF663399' } } },
    ],
    editAs: 'oneCells',
  };
}

function inspect(cell, expectedAnchor) {
  const value = cell.note;
  assert.equal(cell.value, 25);
  assert.deepEqual(value.texts, note().texts);
  assert.equal(value.editAs, 'oneCells');
  if (expectedAnchor !== undefined) assert.equal(value.anchor, expectedAnchor);
}

function injectAnchor(bytes) {
  const files = unzipSync(bytes);
  const path = 'xl/drawings/vmlDrawing1.vml';
  assert.ok(files[path], 'note VML exists');
  const xml = strFromU8(files[path]);
  assert.match(xml, /<x:Anchor>[^<]*<\/x:Anchor>/);
  files[path] = strToU8(
    xml.replace(/(<x:Anchor>)[^<]*(<\/x:Anchor>)/, (_, open, close) => `${open}${anchor}${close}`),
  );
  return zipSync(files);
}

function vmlAnchor(bytes) {
  const files = unzipSync(bytes);
  const xml = strFromU8(files['xl/drawings/vmlDrawing1.vml']);
  return xml.match(/<x:Anchor>([^<]*)<\/x:Anchor>/)?.[1];
}

for (const Writer of libraries) {
  const seed = new Writer.Workbook();
  const sheet = seed.addWorksheet('Notes');
  sheet.getCell('D5').value = 25;
  sheet.getCell('D5').note = note();
  const positioned = injectAnchor(await seed.xlsx.writeBuffer());
  assert.equal(vmlAnchor(positioned), anchor);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(positioned);
    inspect(loaded.getWorksheet('Notes').getCell('D5'), anchor);
    const second = await loaded.xlsx.writeBuffer();
    assert.equal(vmlAnchor(second), Reader === ExcelJS ? '4, 6, 3, 14, 6, 2, 7, 16' : anchor);
    for (const SecondReader of libraries) {
      const copy = await new SecondReader.Workbook().xlsx.load(second);
      inspect(copy.getWorksheet('Notes').getCell('D5'), Reader === ExcelTS ? anchor : undefined);
    }
  }
}

console.log(
  `Verified custom note position across ${libraries.length ** 2} transfers and ${libraries.length ** 3} second reads`,
);
