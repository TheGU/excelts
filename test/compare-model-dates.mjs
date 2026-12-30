#!/usr/bin/env node
// Compare shared Date references across structured model transfers.
// Usage: node test/compare-model-dates.mjs /tmp/excelts-reference [--reference]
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

const initial = new Date('2020-01-02T00:00:00.000Z');
const changed = '2025-01-02T00:00:00.000Z';
const expected = (edited) => (edited ? changed : initial.toISOString());

function setup(Library, date1904) {
  const book = new Library.Workbook();
  book.properties.date1904 = date1904;
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  one.addRow([initial, initial, { formula: 'A1', result: initial }, new Date(initial)]);
  one.getCell('C1').numFmt = 'yyyy-mm-dd';
  one.getCell('E1').dataValidation = {
    type: 'date',
    operator: 'greaterThan',
    formulae: [initial],
  };
  two.getCell('A1').value = initial;
  two.getCell('E1').dataValidation = {
    type: 'date',
    operator: 'greaterThan',
    formulae: [initial],
  };
  return book;
}

function getCells(book) {
  const one = book.getWorksheet('One');
  const two = book.getWorksheet('Two');
  return [
    one.getCell('A1'),
    one.getCell('B1'),
    one.getCell('C1'),
    one.getCell('D1'),
    one.getCell('E1'),
    two.getCell('A1'),
    two.getCell('E1'),
  ];
}

function checkLinks(book, crossTab, label) {
  const [a, b, formula, independent, validation, other, otherValidation] = getCells(book);
  assert.equal(a.value, b.value, `${label}: live A/B date`);
  assert.equal(a.value, formula.value.result, `${label}: formula result`);
  assert.notEqual(a.value, independent.value, `${label}: independent date`);
  assert.equal(a.value === other.value, crossTab, `${label}: cross-tab cell date`);
  if (validation.dataValidation) {
    assert.equal(
      validation.dataValidation.formulae[0] === a.value,
      true,
      `${label}: validation date`,
    );
    assert.equal(
      validation.dataValidation.formulae[0] === otherValidation.dataValidation.formulae[0],
      crossTab,
      `${label}: cross-tab validation date`,
    );
  }
}

function checkValues(book, edited, kind, label, offset = 0) {
  const crossTab = kind === 'workbook';
  const bound = (changed) =>
    new Date(Date.parse(expected(changed)) + offset * 86400000).toISOString();
  const [a, b, formula, independent, validation, other, otherValidation] = getCells(book);
  const values = [
    a.value,
    b.value,
    formula.value.result,
    independent.value,
    validation.dataValidation?.formulae[0],
    other.value,
    otherValidation.dataValidation.formulae[0],
  ];
  assert.deepEqual(
    values.map((date) => date?.toISOString()),
    [
      expected(edited),
      expected(edited),
      expected(edited),
      initial.toISOString(),
      kind === 'row' ? undefined : bound(edited),
      expected(crossTab && edited),
      bound(crossTab && edited),
    ],
    `${label}: date values`,
  );
  assert.equal(formula.value.formula, 'A1', `${label}: formula`);
  assert.equal(formula.numFmt, 'yyyy-mm-dd', `${label}: formula date format`);
}

function transfer(source, kind) {
  const one = source.getWorksheet('One');
  const model = structuredClone(
    kind === 'workbook' ? source.model : kind === 'worksheet' ? one.model : one.getRow(1).model,
  );
  const copy = new source.constructor();
  if (kind === 'workbook') copy.model = model;
  else {
    copy.properties.date1904 = source.properties.date1904;
    copy.addWorksheet('One');
    if (kind === 'worksheet') copy.getWorksheet('One').model = model;
    else copy.getWorksheet('One').getRow(1).model = model;
    copy.addWorksheet('Two');
    copy.getWorksheet('Two').getCell('A1').value = new Date(initial);
    copy.getWorksheet('Two').getCell('E1').dataValidation = {
      type: 'date',
      operator: 'greaterThan',
      formulae: [new Date(initial)],
    };
  }
  return copy;
}

for (const [name, Library] of libraries) {
  const sheet = new Library.Workbook().addWorksheet();
  const stamp = new Date(initial);
  const master = sheet.getCell('D1');
  master.value = stamp;
  sheet.getCell('E1').merge(master);
  assert.equal(sheet.getRow(1).values[5], stamp, name);
  sheet.getCell('A1').value = { formula: 'D1', result: stamp };
  sheet.mergeCells('A1:C3');
  for (const values of [
    sheet.getRow(2).values,
    sheet.getColumn(3).values,
    sheet.getSheetValues()[3],
  ]) {
    assert.notEqual(values[1], values[2], name);
    assert.equal(values[1].result, stamp, name);
    assert.equal(values[2].result, stamp, name);
  }
}

let transfers = 0;
let pairs = 0;
for (const date1904 of [false, true]) {
  for (const kind of ['row', 'worksheet', 'workbook']) {
    for (const [name, Library] of libraries) {
      const source = setup(Library, date1904);
      checkLinks(source, true, `${name} live`);
      const copy = transfer(source, kind);
      assert.equal(copy.properties.date1904, date1904);
      const crossTab = kind === 'workbook';
      checkLinks(copy, crossTab, `${name} ${kind} restore`);
      getCells(copy)[0].value.setUTCFullYear(2025);
      checkValues(source, false, 'workbook', `${name} ${kind} source`);
      checkValues(copy, true, kind, `${name} ${kind} edited`);

      const bytes = await copy.xlsx.writeBuffer();
      for (const [readerName, Reader] of libraries) {
        const label = `${name} ${kind} ${date1904 ? '1904' : '1900'} -> ${readerName}`;
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        // ExcelJS always encodes validation dates against the 1900 epoch.
        // Pin the observed discrepancy independently of ordinary cell dates.
        const offset = !date1904 || name === readerName ? 0 : name === 'ExcelJS' ? 1462 : -1462;
        assert.equal(Boolean(loaded.properties.date1904), date1904);
        checkValues(loaded, true, kind, label, offset);
        const second = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
        checkValues(second, true, kind, `${label} second save`);
        pairs++;
      }
      transfers++;
    }
  }
}
console.log(
  `Verified ${transfers} shared-date model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves, accounting for 1904 validation offsets.`,
);
