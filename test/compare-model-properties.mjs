#!/usr/bin/env node
// Compare shared worksheet properties and tab colors across model transfers.
// Usage: node test/compare-model-properties.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function setup(Library, separate = false) {
  const book = new Library.Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const color = { argb: 'FF102030' };
  const outlineProperties = { summaryBelow: false, summaryRight: true };
  const properties = { ...one.properties, tabColor: color, outlineProperties };
  one.properties = properties;
  two.properties = separate ? structuredClone(properties) : properties;
  book.addWorksheet('Three', { properties: { tabColor: color, outlineProperties } });
  one.getCell('A1').value = 'Title';
  one.getCell('A1').font = { color };
  return book;
}

function checkLinks(book, shared, label) {
  const [one, two, three] = book.worksheets;
  assert.equal(one.properties === two.properties, shared, `${label}: properties`);
  assert.equal(
    one.properties.outlineProperties === two.properties.outlineProperties,
    shared,
    `${label}: outline`,
  );
  assert.equal(one.properties.tabColor === two.properties.tabColor, shared, `${label}: tab color`);
  assert.equal(one.properties.tabColor, one.getCell('A1').font.color, `${label}: font color`);
  assert.notEqual(one.properties, three.properties, `${label}: separate sheet`);
  assert.equal(
    one.properties.outlineProperties,
    three.properties.outlineProperties,
    `${label}: shared outline`,
  );
  assert.equal(one.properties.tabColor, three.properties.tabColor, `${label}: shared color`);
}

function edit(book) {
  const [one, two, three] = book.worksheets;
  one.properties.defaultRowHeight = 28;
  two.properties.outlineProperties.summaryRight = false;
  three.properties.tabColor.argb = 'FF778899';
}

function values(book) {
  const [one, two, three] = book.worksheets;
  return [
    one.properties.defaultRowHeight,
    two.properties.defaultRowHeight,
    one.properties.outlineProperties.summaryRight,
    two.properties.outlineProperties.summaryRight,
    three.properties.outlineProperties.summaryRight,
    one.properties.tabColor.argb,
    two.properties.tabColor.argb,
    three.properties.tabColor.argb,
    one.getCell('A1').font.color?.argb,
  ];
}

const baseline = (separate) =>
  separate
    ? [28, 15, true, false, true, 'FF778899', 'FF102030', 'FF778899', 'FF778899']
    : [28, 28, false, false, false, 'FF778899', 'FF778899', 'FF778899', 'FF778899'];
const initial = [15, 15, true, true, true, 'FF102030', 'FF102030', 'FF102030', 'FF102030'];

let transfers = 0;
let pairs = 0;
for (const [name, Library] of libraries) {
  for (const separate of [false, true]) {
    const source = setup(Library, separate);
    checkLinks(source, !separate, `${name} live`);
    const copy = new Library.Workbook();
    copy.model = structuredClone(source.model);
    checkLinks(copy, !separate, `${name} restored`);
    edit(copy);
    assert.deepEqual(values(source), initial, `${name}: source unchanged`);
    assert.deepEqual(values(copy), baseline(separate), `${name}: edited values`);

    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const label = `${name}${separate ? ' separate' : ''} -> ${readerName}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(values(loaded), baseline(separate), label);
      const second = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      assert.deepEqual(values(second), baseline(separate), `${label} second save`);
      pairs++;
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} worksheet-properties model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
