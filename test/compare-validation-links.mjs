#!/usr/bin/env node
// Usage: node test/compare-validation-links.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = process.argv.includes('--reference')
  ? null
  : (await import('@thegu/excelts')).default;
const libs = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];
const date0 = '2020-01-02T00:00:00.000Z';
const date1 = '2020-01-03T00:00:00.000Z';

function setup(Library) {
  const book = new Library.Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const rule = { type: 'whole', operator: 'between', allowBlank: true, formulae: [1, 10] };
  for (const [sheet, address, validation] of [
    [one, 'A1', rule],
    [one, 'B1', rule],
    [one, 'C1', { ...rule }],
    [one, 'D1', structuredClone(rule)],
    [two, 'A1', rule],
  ])
    sheet.getCell(address).dataValidation = validation;
  const date = new Date(date0);
  for (const sheet of [one, two])
    sheet.getCell('E1').dataValidation = {
      type: 'date',
      operator: 'greaterThan',
      formulae: [date],
    };
  return book;
}

const cells = (book) =>
  ['One!A1', 'One!B1', 'One!C1', 'One!D1', 'Two!A1', 'One!E1', 'Two!E1'].map((key) => {
    const [tab, cell] = key.split('!');
    return book.getWorksheet(tab).getCell(cell);
  });

function links(book, cross, label) {
  const [a, b, c, d, x, e, f] = cells(book);
  assert.equal(a.dataValidation, b.dataValidation, `${label}: A/B rule`);
  assert.equal(a.dataValidation === x.dataValidation, cross, `${label}: cross-tab rule`);
  assert.equal(
    a.dataValidation.formulae,
    c.dataValidation.formulae,
    `${label}: shared formula array`,
  );
  assert.notEqual(a.dataValidation, c.dataValidation, `${label}: separate C rule`);
  assert.notEqual(a.dataValidation, d.dataValidation, `${label}: independent D rule`);
  assert.notEqual(
    a.dataValidation.formulae,
    d.dataValidation.formulae,
    `${label}: independent D array`,
  );
  assert.notEqual(
    e.dataValidation.formulae,
    f.dataValidation.formulae,
    `${label}: separate date arrays`,
  );
  assert.equal(
    e.dataValidation.formulae[0] === f.dataValidation.formulae[0],
    cross,
    `${label}: shared date`,
  );
}

function values(book, edited, cross, label) {
  const upper = edited ? 20 : 10;
  const allow = !edited;
  const crossUpper = cross ? upper : 10;
  const crossAllow = !cross || allow;
  const dateOne = edited ? date1 : date0;
  const dateTwo = cross ? dateOne : date0;
  const [a, b, c, d, x, e, f] = cells(book);
  assert.deepEqual(
    [a, b, c, d, x].map((v) => v.dataValidation.formulae),
    [
      [1, upper],
      [1, upper],
      [1, upper],
      [1, 10],
      [1, crossUpper],
    ],
    `${label}: formulae`,
  );
  assert.deepEqual(
    [a, b, c, d, x].map((v) => !!v.dataValidation.allowBlank),
    [allow, allow, true, true, crossAllow],
    `${label}: allowBlank`,
  );
  assert.deepEqual(
    [e, f].map((v) => v.dataValidation.formulae[0].toISOString()),
    [dateOne, dateTwo],
    `${label}: dates`,
  );
}

let transfers = 0;
let pairs = 0;
for (const [name, Library] of libs)
  for (const kind of ['worksheet', 'workbook']) {
    const source = setup(Library);
    const model = structuredClone(
      kind === 'workbook' ? source.model : source.getWorksheet('One').model,
    );
    const copy = new Library.Workbook();
    if (kind === 'workbook') copy.model = model;
    else {
      copy.addWorksheet('One').model = model;
      copy.addWorksheet('Two').model = structuredClone(source.getWorksheet('Two').model);
    }
    const cross = kind === 'workbook';
    links(copy, cross, `${name} ${kind} restore`);
    const [a, , , , , dateCell] = cells(copy);
    a.dataValidation.allowBlank = false;
    a.dataValidation.formulae[1] = 20;
    dateCell.dataValidation.formulae[0].setUTCDate(3);
    values(source, false, true, `${name} source`);
    values(copy, true, cross, `${name} ${kind}`);
    links(copy, cross, `${name} edited ${kind}`);

    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libs) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const label = `${kind} ${name} -> ${readerName}`;
      values(loaded, true, cross, label);
      const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      values(again, true, cross, `${label} second save`);
      pairs++;
    }
    transfers++;
  }
console.log(
  `Verified ${transfers} data-validation model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
