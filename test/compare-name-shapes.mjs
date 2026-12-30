#!/usr/bin/env node
// Compare named range rectangle construction with ExcelJS 4.4.0.
// Usage: node test/compare-name-shapes.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function inspect(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;

  // Sparse vertical growth should absorb adjacent cells into the first column.
  names.add('Data!A1:C1', 'Stepped');
  names.add('Data!A2:B2', 'Stepped');
  names.add('Data!A3', 'Stepped');

  // A hole in a rectangle causes ExcelJS to retain the vertical-first pieces.
  names.add('Data!A1:D4', 'Punctured');
  names.remove('Data!B2', 'Punctured');

  // Overlap and insertion order must produce a stable, canonical shape.
  names.add('Data!C1:E2', 'Overlap');
  names.add('Data!A1:C1', 'Overlap');
  names.add('Data!B2:D3', 'Overlap');
  names.add('Data!B2:D3', 'Reordered');
  names.add('Data!A1:C1', 'Reordered');
  names.add('Data!C1:E2', 'Reordered');

  const stepped = names.getRanges('Stepped').ranges;
  const punctured = names.getRanges('Punctured').ranges;
  const overlap = names.getRanges('Overlap').ranges;
  const reordered = names.getRanges('Reordered').ranges;
  const supplied = names.getMatrix('Supplied');
  supplied.addCell('Data!$A$1');
  supplied.addCell('Data!$B$1');
  supplied.addCell('Data!$A$2');
  supplied.addCell('Data!$B$2');
  const suppliedRanges = names.getRanges('Supplied', supplied).ranges;
  const model = names.model;
  return { stepped, punctured, overlap, reordered, suppliedRanges, model };
}

const expected = {
  stepped: ['Data!$A$1:$A$3', 'Data!$B$1:$B$2', 'Data!$C$1'],
  punctured: ['Data!$A$1:$A$4', 'Data!$B$1:$D$1', 'Data!$C$2:$D$4', 'Data!$B$3:$B$4'],
  overlap: ['Data!$A$1:$E$1', 'Data!$B$2:$D$3', 'Data!$E$2'],
  reordered: ['Data!$A$1:$E$1', 'Data!$B$2:$D$3', 'Data!$E$2'],
  suppliedRanges: ['Data!$A$1:$B$2'],
  model: [
    { name: 'Stepped', ranges: ['Data!$A$1:$A$3', 'Data!$B$1:$B$2', 'Data!$C$1'] },
    {
      name: 'Punctured',
      ranges: ['Data!$A$1:$A$4', 'Data!$B$1:$D$1', 'Data!$C$2:$D$4', 'Data!$B$3:$B$4'],
    },
    { name: 'Overlap', ranges: ['Data!$A$1:$E$1', 'Data!$B$2:$D$3', 'Data!$E$2'] },
    { name: 'Reordered', ranges: ['Data!$A$1:$E$1', 'Data!$B$2:$D$3', 'Data!$E$2'] },
    { name: 'Supplied', ranges: ['Data!$A$1:$B$2'] },
  ],
};

for (const Lib of libraries) assert.deepEqual(inspect(Lib), expected);

// Cover every occupancy pattern of a 3 by 3 grid. Build each pattern
// with reversed point additions and again by cutting holes in a rectangle.
function patterns(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const points = ['A1', 'B1', 'C1', 'A2', 'B2', 'C2', 'A3', 'B3', 'C3'];
  const result = [];
  for (let mask = 0; mask < 512; mask++) {
    names.model = [];
    names.add('Data!A1:C3', 'Cut');
    for (let i = points.length - 1; i >= 0; i--) {
      const ref = 'Data!' + points[i];
      if (mask & (1 << i)) names.add(ref, 'Added');
      else names.remove(ref, 'Cut');
    }
    const added = names.getRanges('Added').ranges;
    assert.deepEqual(names.getRanges('Cut').ranges, added, 'mask ' + mask);
    result.push(added);
  }
  return result;
}
const referencePatterns = patterns(ExcelJS);
if (ExcelTS) assert.deepEqual(patterns(ExcelTS), referencePatterns);

for (const Writer of libraries) {
  const book = new Writer.Workbook();
  book.addWorksheet('Data');
  book.definedNames.add('Data!A1:C1', 'Stepped');
  book.definedNames.add('Data!A2:B2', 'Stepped');
  book.definedNames.add('Data!A3', 'Stepped');
  book.definedNames.add('Data!A1:D4', 'Punctured');
  book.definedNames.remove('Data!B2', 'Punctured');
  const expectedModel = [
    { name: 'Stepped', ranges: expected.stepped },
    { name: 'Punctured', ranges: expected.punctured },
  ];
  assert.deepEqual(book.definedNames.model, expectedModel);
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(copy.definedNames.model, expectedModel);
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries) {
      assert.deepEqual(
        (await new Next.Workbook().xlsx.load(saved)).definedNames.model,
        expectedModel,
      );
    }
  }
}
console.log(
  `Verified 512 named range patterns, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
