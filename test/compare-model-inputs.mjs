// Compare runtime and declared ExcelJS cell model inputs across assignment routes.
// Usage: node test/compare-model-inputs.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function liveModel(Library) {
  const book = new Library.Workbook();
  const cell = book.addWorksheet('Input').getCell('B2');
  cell.value = 23;
  cell.font = { bold: true, color: { argb: 'FFFF0000' } };
  cell.note = 'Note';
  return structuredClone(cell.model);
}

const declared = {
  address: { row: '2', col: '2', address: 'B2', $col$row: '$B$2' },
  type: 2,
  value: 23,
  style: {},
  master: '',
  comment: { texts: [{ text: 'Note' }] },
};

function assertCell(cell, label) {
  assert.equal(cell.value, 23, label);
  assert.equal(cell.note?.texts?.[0]?.text ?? cell.note, 'Note', label);
}

let transfers = 0;
for (const Writer of libraries) {
  for (const [shape, model] of [
    ...libraries.map((Source) => [Source === ExcelJS ? 'ExcelJS' : 'ExcelTS', liveModel(Source)]),
    ...(Writer === ExcelTS ? [['declared', declared]] : []),
  ]) {
    for (const route of ['standalone', 'row']) {
      const book = new Writer.Workbook();
      const sheet = book.addWorksheet('Input');
      if (route === 'standalone') sheet.getCell('B2').model = structuredClone(model);
      else sheet.getRow(2).model = { number: 2, cells: [structuredClone(model)] };
      assertCell(sheet.getCell('B2'), `${Writer.name} ${shape} ${route}`);
      const output = sheet.getCell('B2').model;
      assert.equal(output.address, 'B2');
      assert.equal(output.comment.type, 'note');
      if (shape !== 'declared') assert.equal(output.style.font.bold, true);
      const bytes = await book.xlsx.writeBuffer();
      for (const Reader of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        assertCell(
          loaded.getWorksheet('Input').getCell('B2'),
          `${Writer.name} ${shape} ${route} -> ${Reader.name}`,
        );
        if (shape !== 'declared') assert.equal(loaded.getWorksheet().getCell('B2').font.bold, true);
        transfers++;
      }
    }
  }
}

// The upstream setter does not consume its own declaration shape.
const invalid = new ExcelJS.Workbook();
const sheet = invalid.addWorksheet('DeclaredFailure');
assert.throws(() => {
  sheet.getRow(2).model = { number: 2, cells: [structuredClone(declared)] };
}, /needs a Row/);
sheet.getCell('B2').model = structuredClone(declared);
await assert.rejects(invalid.xlsx.writeBuffer(), /margins/);
console.log(
  `Verified ${transfers} model input XLSX transfers across ${libraries.length} libraries`,
);
