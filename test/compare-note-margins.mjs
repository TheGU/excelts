#!/usr/bin/env node
// Compare numeric note margins, including boxed Number inputs, across XLSX paths.
// Usage: node test/compare-note-margins.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const primitiveMargins = [0.1, 0.2, 0.3, 0.4];
const boxedMargins = primitiveMargins.map((value) => new Number(value));

function note(inset) {
  return {
    texts: [{ text: 'One' }, { text: 'Two' }],
    margins: { insetmode: 'custom', inset },
  };
}

function checkNote(actual, expectedInset) {
  assert.deepEqual(actual.texts, [{ text: 'One' }, { text: 'Two' }]);
  assert.equal(actual.margins.insetmode, 'custom');
  assert.deepEqual(actual.margins.inset, expectedInset);
  for (const value of actual.margins.inset) assert.equal(typeof value, 'number');
}

function checkVml(bytes) {
  const files = unzipSync(bytes);
  const vml = Object.entries(files)
    .filter(([path]) => /^xl\/drawings\/vmlDrawing\d+\.vml$/.test(path))
    .map(([, data]) => new TextDecoder().decode(data))
    .join('\n');
  assert.equal(vml.match(/inset=['"]1mm,2mm,3mm,4mm['"]/g)?.length, 2);
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
    const sheet = book.addWorksheet('Notes');
    sheet.addRow([1, 2]);
    const primitive = note(primitiveMargins.slice());
    const boxed = note(boxedMargins.slice());
    sheet.getCell('A1').note = primitive;
    sheet.getCell('B1').note = boxed;

    // Ordinary arrays stay live in both APIs. ExcelTS detaches boxed margins
    // into primitive numbers. ExcelJS retains the assigned note object.
    assert.equal(sheet.getCell('A1').note, primitive);
    if (Writer === ExcelJS) {
      assert.equal(sheet.getCell('B1').note, boxed);
      assert.ok(sheet.getCell('B1').note.margins.inset.every((value) => value instanceof Number));
    } else {
      assert.notEqual(sheet.getCell('B1').note, boxed);
      checkNote(sheet.getCell('B1').note, primitiveMargins);
    }

    let bytes;
    if (streaming) {
      sheet.commit();
      await book.commit();
      bytes = book.stream.read();
    } else {
      bytes = await book.xlsx.writeBuffer();
    }
    checkVml(bytes);

    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const loadedSheet = copy.getWorksheet('Notes');
      checkNote(loadedSheet.getCell('A1').note, primitiveMargins);
      checkNote(loadedSheet.getCell('B1').note, primitiveMargins);
    }
  }
}
console.log(
  `Verified primitive and boxed note margins across ${libraries.length ** 2 * 2} writer-reader cases`,
);
