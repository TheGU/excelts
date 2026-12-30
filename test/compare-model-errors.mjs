#!/usr/bin/env node
// Compare shared error records across structured model transfers.
// Usage: node test/compare-model-errors.mjs /tmp/excelts-reference [--reference]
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

function setup(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('One');
  const error = { error: '#N/A' };
  sheet.getCell('A1').value = error;
  sheet.getCell('B1').value = error;
  sheet.getCell('C1').value = { formula: 'NA()', result: error };
  sheet.getCell('D1').value = { formula: '1/0', result: error };
  sheet.getCell('E1').value = structuredClone(error);
  return book;
}

function cells(book) {
  return ['A1', 'B1', 'C1', 'D1', 'E1'].map((address) => book.getWorksheet('One').getCell(address));
}

function errorOf(value) {
  if (value?.error) return value;
  if (value?.result?.error) return value.result;
  return undefined;
}

function assertIdentity([a, b, c, d, e], label) {
  const ae = errorOf(a.value);
  const be = errorOf(b.value);
  const ce = errorOf(c.value);
  const de = errorOf(d.value);
  const ee = errorOf(e.value);
  assert.equal(ae, be, `${label}: A/B errors share identity`);
  assert.equal(ae, ce, `${label}: A/C errors share identity`);
  assert.equal(ae, de, `${label}: A/D errors share identity`);
  assert.notEqual(ae, ee, `${label}: E error is independent`);
  assert.deepEqual(
    [
      a.value.error ? 'direct' : 'formula',
      c.formula ?? c.value.formula,
      d.formula ?? d.value.formula,
    ],
    ['direct', 'NA()', '1/0'],
  );
}

function transfer(book, kind) {
  const sheet = book.getWorksheet('One');
  const model = structuredClone(
    kind === 'workbook' ? book.model : kind === 'worksheet' ? sheet.model : sheet.getRow(1).model,
  );
  const tab = kind === 'workbook' ? model.worksheets[0] : model;
  const row = kind === 'row' ? model : tab.rows[0];
  assertIdentity(
    row.cells.map((cell) => ({
      value:
        cell.value ?? (cell.formula ? { formula: cell.formula, result: cell.result } : undefined),
    })),
    `${kind} snapshot`,
  );
  const copy = new book.constructor();
  if (kind === 'workbook') copy.model = model;
  else {
    copy.addWorksheet('One');
    if (kind === 'worksheet') copy.getWorksheet('One').model = model;
    else copy.getWorksheet('One').getRow(1).model = model;
  }
  assertIdentity(cells(copy), `${kind} restored`);
  return copy;
}

function assertEffective(book, expectedCode, label) {
  const [a, b, c, d, e] = cells(book);
  assert.deepEqual(
    [a.value.error, b.value.error, c.value.result.error, d.value.result.error, e.value.error],
    [expectedCode, expectedCode, expectedCode, expectedCode, '#N/A'],
    `${label}: error codes`,
  );
  assert.deepEqual([c.formula, d.formula], ['NA()', '1/0'], `${label}: formulas`);
}

const edits = [
  [
    'value',
    (a) => {
      a.value.error = '#DIV/0!';
    },
  ],
  [
    'result',
    (a, _b, c) => {
      c.result.error = '#DIV/0!';
    },
  ],
  [
    'value.result',
    (a, _b, c) => {
      c.value.result.error = '#DIV/0!';
    },
  ],
];
let transfers = 0;
let pairs = 0;
for (const kind of ['row', 'worksheet', 'workbook']) {
  for (const [name, Library] of libraries) {
    for (const [editName, edit] of edits) {
      const source = setup(Library);
      const copy = transfer(source, kind);
      edit(...cells(copy));
      assertEffective(source, '#N/A', `${kind} ${name} ${editName} source`);
      assertEffective(copy, '#DIV/0!', `${kind} ${name} ${editName} copy`);
      const bytes = await copy.xlsx.writeBuffer();
      for (const [readerName, Reader] of libraries) {
        const label = `${kind} ${name} ${editName} -> ${readerName}`;
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        assertEffective(loaded, '#DIV/0!', label);
        const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
        assertEffective(again, '#DIV/0!', `${label} second save`);
        pairs++;
      }
      transfers++;
    }
  }
}
console.log(
  `Verified ${transfers} shared-error model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
