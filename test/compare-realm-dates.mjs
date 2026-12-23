#!/usr/bin/env node
// Compare dates created in another JavaScript realm in the browser bundles.
// Usage: node test/compare-realm-dates.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { runInNewContext } from 'node:vm';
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
const libraries = [
  ['ExcelJS', browserScript(requireRef.resolve('exceljs/dist/exceljs.js'), 'ExcelJS')],
];
if (!referenceOnly)
  libraries.push(['ExcelTS', browserScript(resolve('dist/excelts.js'), 'ExcelTS')]);
const stamp = '2020-02-03T04:05:06.000Z';
const makeDate = () => runInNewContext(`new Date(${JSON.stringify(stamp)})`);
const iso = (value) => Date.prototype.toISOString.call(value);

function build(api, date1904) {
  const book = new api.Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet('Dates');
  const cellDate = makeDate();
  sheet.getCell('A1').value = cellDate;
  sheet.getCell('B1').value = { formula: 'A1', result: makeDate() };
  sheet.getCell('C1').dataValidation = {
    type: 'date',
    operator: 'greaterThan',
    formulae: [makeDate()],
  };
  sheet.addTable({
    name: 'RealmDates',
    ref: 'E1',
    columns: [{ name: 'When' }],
    rows: [[makeDate()]],
  });
  return book;
}
function modelCopy(book, scope) {
  const clone = new book.constructor();
  if (scope === 'workbook') clone.model = structuredClone(book.model);
  else {
    clone.properties.date1904 = book.properties.date1904;
    const source = book.getWorksheet('Dates');
    const target = clone.addWorksheet('Dates');
    target.model = structuredClone(source.model);
  }
  return clone;
}
function checkDates(book, label, date1904, reader) {
  assert.equal(Boolean(book.properties.date1904), date1904, label);
  const sheet = book.getWorksheet('Dates');
  for (const address of ['A1', 'E2']) {
    assert.equal(sheet.getCell(address).type, 4, `${label} ${address} type`);
    assert.equal(iso(sheet.getCell(address).value), stamp, `${label} ${address}`);
  }
  assert.equal(sheet.getCell('B1').formula, 'A1', label);
  assert.equal(iso(sheet.getCell('B1').result), stamp, `${label} cached formula`);
  // ExcelJS always interprets validation serials using the 1900 system.
  const limit = reader === 'ExcelJS' && date1904 ? '2016-02-02T04:05:06.000Z' : stamp;
  assert.equal(
    iso(sheet.getCell('C1').dataValidation.formulae[0]),
    limit,
    `${label} validation bound`,
  );
  if (!reader)
    assert.equal(iso(sheet.getTable('RealmDates').table.rows[0][0]), stamp, `${label} table body`);
}

async function load({ api, Bytes }, bytes) {
  return new api.Workbook().xlsx.load(new Bytes(bytes));
}

let copies = 0,
  transfers = 0,
  secondReads = 0;
for (const date1904 of [false, true]) {
  const reference = libraries[0][1];
  const upstream = build(reference.api, date1904);
  const sheet = upstream.getWorksheet('Dates');
  // Foreign objects remain editable but ExcelJS classifies these dates as text.
  for (const address of ['A1', 'E2']) {
    assert.equal(iso(sheet.getCell(address).value), stamp);
    assert.equal(sheet.getCell(address).type, 3);
  }
  assert.equal(iso(sheet.getCell('B1').result), stamp);
  await assert.rejects(upstream.xlsx.writeBuffer(), /could not understand type of value/);
  sheet.getCell('B1').value = null;
  const textCopy = (await load(reference, await upstream.xlsx.writeBuffer())).getWorksheet('Dates');
  for (const address of ['A1', 'E2'])
    assert.equal(textCopy.getCell(address).value, JSON.stringify(stamp));
  assert.equal(iso(textCopy.getCell('C1').dataValidation.formulae[0]), stamp);
  if (referenceOnly) continue;
  const source = build(libraries[1][1].api, date1904);
  for (const scope of ['workbook', 'worksheet']) {
    const copy = modelCopy(source, scope);
    checkDates(copy, scope, date1904);
    copies++;
    const bytes = await copy.xlsx.writeBuffer();
    for (const [name, reader] of libraries) {
      const loaded = await load(reader, bytes);
      checkDates(loaded, `${scope} -> ${name}`, date1904, name);
      transfers++;
      const second = await loaded.xlsx.writeBuffer();
      for (const [nextName, next] of libraries) {
        checkDates(
          await load(next, second),
          `${scope} -> ${name} -> ${nextName}`,
          date1904,
          nextName,
        );
        secondReads++;
      }
    }
  }
}
console.log(
  `Verified both ExcelJS realm baselines, ${copies} model copies, ${transfers} transfers and ${secondReads} second reads.`,
);
