#!/usr/bin/env node
// Compare defined-name model replacement and retained handles with ExcelJS 4.4.0.
// Usage: node test/compare-name-model.mjs /tmp/excelts-reference [--reference]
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

function prepare(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  const input = [
    { name: 'Empty', ranges: [] },
    { name: 'Values', ranges: ['Data!$B$1'] },
    { name: 'Other', ranges: ['Data!$D$7'] },
    { name: 'Values', ranges: ['Data!$C$4'] },
  ];
  names.model = input;
  input[3].ranges.push('Data!$D$5');
  assert.deepEqual(Object.keys(names.matrixMap), ['Empty', 'Values', 'Other']);
  assert.deepEqual(names.model, [
    { name: 'Values', ranges: ['Data!$C$4'] },
    { name: 'Other', ranges: ['Data!$D$7'] },
  ]);
  const previous = names.matrixMap;
  const old = names.getMatrix('Values');
  old.template = { tag: 'old' };
  const seen = [];
  names.forEach((name, point) => {
    seen.push(name + ' ' + point.address);
    if (name === 'Values')
      names.model = [
        { name: 'Empty', ranges: [] },
        { name: 'Values', ranges: ['Data!$E$6'] },
        { name: 'Block', ranges: ['Data!$F$2:$G$3'] },
      ];
  });
  assert.deepEqual(seen, ['Values C4', 'Other D7']);
  assert.notEqual(previous, names.matrixMap);
  assert.equal(previous.Values, old);
  const current = names.getMatrix('Values');
  assert.notEqual(old, current);
  assert.equal(current.template, undefined);
  assert.equal(old.getCell('Data!H8').tag, 'old');
  current.addCell('Data!J10');
  assert.deepEqual(names.getRanges('Alias', old).ranges, ['Data!$C$4', 'Data!$H$8']);
  assert.deepEqual(names.model, expectedModel);
  return book;
}

const expectedModel = [
  { name: 'Values', ranges: ['Data!$E$6', 'Data!$J$10'] },
  { name: 'Block', ranges: ['Data!$F$2:$G$3'] },
];
for (const Writer of libraries) {
  const bytes = await prepare(Writer).xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(copy.definedNames.model, expectedModel);
    assert.deepEqual(Object.keys(copy.definedNames.matrixMap), ['Values', 'Block']);
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries)
      assert.deepEqual(
        (await new Next.Workbook().xlsx.load(saved)).definedNames.model,
        expectedModel,
      );
  }
}
console.log(
  `Verified defined-name model replacement, retained handles, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
