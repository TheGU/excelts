#!/usr/bin/env node
// Compare table selectors in formula-valued workbook defined names.
// Usage: node test/compare-name-selectors.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const workbookPath = 'xl/workbook.xml';
const expressions = [
  ['Revenue', 'SUM(Sales[Net, USD])'],
  ['SingleColumn', 'Sales[Net, USD]'],
  ['DataColumn', 'SUM(Sales[[#Data],[Net, USD]])'],
  ['ColumnRange', 'SUM(Sales[[Team]:[Net, USD]])'],
  ['DataRows', 'ROWS(Sales[#Data])'],
];

async function fixture() {
  const book = new ExcelJS.Workbook();
  const report = book.addWorksheet('Report');
  report.addTable({
    name: 'Sales',
    ref: 'A1',
    columns: [{ name: 'Team' }, { name: 'Net, USD' }],
    rows: [
      ['A', 2],
      ['B', 4],
    ],
  });
  report.getCell('D1').value = { formula: 'Revenue', result: 6 };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[workbookPath]);
  const names =
    '<definedNames>' +
    expressions
      .map(([name, formula]) => `<definedName name="${name}">${formula}</definedName>`)
      .join('') +
    '</definedNames>';
  files[workbookPath] = strToU8(xml.replace('</sheets>', `</sheets>${names}`));
  return Buffer.from(zipSync(files));
}

function nameEntries(bytes) {
  const xml = strFromU8(unzipSync(bytes)[workbookPath]);
  return [...xml.matchAll(/<definedName\b([^>]*)>(.*?)<\/definedName>/gs)].map((m) => ({
    name: /\bname="([^"]+)"/.exec(m[1])?.[1],
    formula: m[2],
  }));
}

function checkWorkbook(book) {
  const report = book.getWorksheet('Report');
  assert.ok(report);
  assert.equal(report.getCell('D1').formula, 'Revenue');
  assert.equal(report.getCell('D1').result, 6);
  const table = report.getTable('Sales');
  assert.ok(table);
  assert.equal(table.getColumn(0).name, 'Team');
  assert.equal(table.getColumn(1).name, 'Net, USD');
  assert.deepEqual(report.getRow(2).values.slice(1), ['A', 2]);
  assert.deepEqual(report.getRow(3).values.slice(1), ['B', 4]);
}

function checkDefinitions(entries, expected) {
  assert.deepEqual(
    entries,
    expected ? expressions.map(([name, formula]) => ({ name, formula })) : [],
  );
}

const source = await fixture();
checkDefinitions(nameEntries(source), true);
let reads = 0;
for (const Reader of libraries) {
  const book = await new Reader.Workbook().xlsx.load(source);
  checkWorkbook(book);
  if (Reader === ExcelTS)
    assert.deepEqual(
      book.model.definedNameFormulas,
      expressions.map(([name, formula]) => ({ name, formula })),
    );
  reads++;
  const saved = await book.xlsx.writeBuffer();
  const entries = nameEntries(saved);
  checkDefinitions(entries, Reader === ExcelTS);
  for (const Next of libraries) {
    const second = await new Next.Workbook().xlsx.load(saved);
    checkWorkbook(second);
    checkDefinitions(
      nameEntries(await second.xlsx.writeBuffer()),
      Reader === ExcelTS && Next === ExcelTS,
    );
    if (Next === ExcelTS && Reader === ExcelTS)
      assert.deepEqual(
        second.model.definedNameFormulas,
        expressions.map(([name, formula]) => ({ name, formula })),
      );
    reads++;
  }
}
console.log(`Checked table selectors, caches and second saves in ${reads} document reads`);
