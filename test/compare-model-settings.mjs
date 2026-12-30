#!/usr/bin/env node
// Compare shared worksheet settings across structured workbook model transfers.
// Usage: node test/compare-model-settings.mjs /tmp/excelts-reference [--reference]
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

function setup(Library, nestedOnly = false) {
  const book = new Library.Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const equal = book.addWorksheet('Equal');
  const views = [{ state: 'frozen', xSplit: 1 }];
  const view = views[0];
  const margins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
  const headerFooter = { oddHeader: '&CShared' };
  const from = { row: 1, column: 1 };
  const to = { row: 3, column: 2 };
  const autoFilter = { from, to };
  const pageSetup = { orientation: 'landscape', margins };
  const settings = { views, headerFooter, pageSetup, autoFilter };
  Object.assign(one, settings);
  Object.assign(
    two,
    nestedOnly
      ? {
          views: [view],
          headerFooter: { ...headerFooter },
          pageSetup: { ...pageSetup },
          autoFilter: { from, to },
        }
      : settings,
  );
  Object.assign(equal, structuredClone(settings));
  return book;
}

function checkLinks(book, nestedOnly, label) {
  const [one, two, equal] = book.worksheets;
  for (const key of ['views', 'headerFooter', 'pageSetup', 'autoFilter']) {
    assert.equal(one[key] === two[key], !nestedOnly, `${label}: ${key}`);
    assert.notEqual(one[key], equal[key], `${label}: independent ${key}`);
  }
  assert.equal(one.views[0], two.views[0], label);
  assert.equal(one.pageSetup.margins, two.pageSetup.margins, label);
  assert.equal(one.autoFilter.from, two.autoFilter.from, label);
  assert.equal(one.autoFilter.to, two.autoFilter.to, label);
}

function edit(book) {
  const [one, two] = book.worksheets;
  one.views.push({ state: 'split', xSplit: 2 });
  two.views[0].xSplit = 4;
  one.headerFooter.oddHeader = '&CChanged';
  one.pageSetup.orientation = 'portrait';
  two.pageSetup.margins.left = 1.2;
  one.autoFilter.from.row = 2;
  two.autoFilter.to.column = 4;
}

const original = [1, 1, '&CShared', 'landscape', 0.7, 'A1:B3'];
const edited = [2, 4, '&CChanged', 'portrait', 1.2, 'A2:D3'];
const nested = [1, 4, '&CShared', 'landscape', 1.2, 'A2:D3'];

function checkValues(book, expected, label) {
  for (const [index, sheet] of book.worksheets.entries()) {
    const filter = sheet.autoFilter;
    const column = (number) => String.fromCharCode(64 + number);
    const filterRange =
      typeof filter === 'string'
        ? filter
        : `${column(filter.from.column)}${filter.from.row}:${column(filter.to.column)}${filter.to.row}`;
    assert.deepEqual(
      [
        sheet.views.length,
        sheet.views[0].xSplit,
        sheet.headerFooter.oddHeader,
        sheet.pageSetup.orientation,
        sheet.pageSetup.margins.left,
        filterRange,
      ],
      expected[index],
      `${label}: ${sheet.name}`,
    );
  }
}

let transfers = 0;
let pairs = 0;
for (const [name, Library] of libraries) {
  for (const nestedOnly of [false, true]) {
    const source = setup(Library, nestedOnly);
    checkLinks(source, nestedOnly, `${name} live${nestedOnly ? ' nested' : ''}`);
    const copy = new Library.Workbook();
    copy.model = structuredClone(source.model);
    const expected = [edited, nestedOnly ? nested : edited, original];
    checkLinks(copy, nestedOnly, `${name} restored${nestedOnly ? ' nested' : ''}`);
    edit(copy);
    checkValues(source, [original, original, original], `${name} source`);
    checkValues(copy, expected, `${name} edited`);

    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const label = `${name}${nestedOnly ? ' nested' : ''} -> ${readerName}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      checkValues(loaded, expected, label);
      const second = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      checkValues(second, expected, `${label} second save`);
      pairs++;
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} worksheet-settings model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
