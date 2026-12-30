#!/usr/bin/env node
// Compare shared style component identity across structured model transfers.
// Usage: node test/compare-model-components.mjs /tmp/excelts-reference [--reference]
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

const components = {
  font: ['bold', false],
  alignment: ['horizontal', 'right'],
  protection: ['hidden', false],
  border: ['top', { style: 'dashed' }],
  fill: ['fgColor', { argb: 'FF0000FF' }],
};
const componentNames = Object.keys(components);

function sharedStyle() {
  return {
    font: { bold: true },
    alignment: { horizontal: 'center' },
    protection: { hidden: true },
    border: { top: { style: 'thin' } },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } },
  };
}

function setup(Library) {
  const book = new Library.Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const style = sharedStyle();
  const a = { ...style, numFmt: '0.00' };
  const b = { ...style, numFmt: '0.000' };
  one.getCell('A1').style = a;
  one.getCell('B1').style = b;
  one.getCell('C1').style = structuredClone(a);
  two.getCell('A1').style = { ...a, numFmt: '0%' };
  for (const [cell, value] of [
    [one.getCell('A1'), 1.25],
    [one.getCell('B1'), 2.5],
    [one.getCell('C1'), 3.75],
    [two.getCell('A1'), 4.5],
  ])
    cell.value = value;
  return book;
}

function transfer(book, kind) {
  const result = new book.constructor();
  if (kind === 'workbook') result.model = structuredClone(book.model);
  else {
    result.addWorksheet('One');
    result.addWorksheet('Two');
    if (kind === 'worksheet') {
      for (const name of ['One', 'Two'])
        result.getWorksheet(name).model = structuredClone(book.getWorksheet(name).model);
    } else {
      result.getWorksheet('One').getRow(1).model = structuredClone(
        book.getWorksheet('One').getRow(1).model,
      );
      result.getWorksheet('Two').getRow(1).model = structuredClone(
        book.getWorksheet('Two').getRow(1).model,
      );
    }
  }
  return result;
}

function cells(book) {
  return ['One!A1', 'One!B1', 'One!C1', 'Two!A1'].map((key) => {
    const [sheet, address] = key.split('!');
    return book.getWorksheet(sheet).getCell(address);
  });
}

function assertLinkedComponents(book, label) {
  const [a, b, c] = cells(book);
  for (const name of componentNames) {
    assert.equal(a.style[name], b.style[name], `${label}: A1/B1 ${name} identity`);
    assert.notEqual(a.style[name], c.style[name], `${label}: A1/C1 ${name} independence`);
  }
  assert.notEqual(a.style, b.style, `${label}: containing styles stay distinct`);
  assert.notEqual(a.style, c.style, `${label}: independent style stays separate`);
  assert.equal(a.numFmt, '0.00');
  assert.equal(b.numFmt, '0.000');
}

function exerciseEdits(book, label) {
  const [a, b, c] = cells(book);
  for (const name of componentNames) {
    const [field, changed] = components[name];
    a.style[name][field] = structuredClone(changed);
    assert.deepEqual(b.style[name][field], changed, `${label}: ${name} edit reaches B1`);
    assert.notDeepEqual(c.style[name][field], changed, `${label}: ${name} edit leaves C1`);
  }
  // Replacing a component breaks that component link and leaves other components linked.
  a.font = { italic: true };
  assert.notEqual(a.style.font, b.style.font, `${label}: replacement breaks font link`);
  assert.equal(b.font.bold, false, `${label}: replacement leaves B1 font`);
  assert.equal(a.alignment, b.alignment, `${label}: replacement preserves alignment link`);
}

function checkSaved(book, kind, label) {
  const [a, b, c, d] = cells(book);
  assert.deepEqual(
    [a, b, c, d].map((cell) => cell.value),
    [1.25, 2.5, 3.75, 4.5],
    label,
  );
  assert.equal(a.font.italic, true, label);
  assert.equal(b.font.bold, undefined, label);
  assert.equal(c.font.bold, true, label);
  assert.deepEqual(
    [a, b, c, d].map((cell) => cell.numFmt),
    ['0.00', '0.000', '0.00', '0%'],
    label,
  );
  for (const cell of [a, b, c, d]) {
    const edited = cell === a || cell === b || (cell === d && kind === 'workbook');
    assert.equal(cell.alignment.horizontal, edited ? 'right' : 'center', label);
    assert.equal(cell.border.top.style, edited ? 'dashed' : 'thin', label);
    assert.equal(cell.fill.fgColor.argb, edited ? 'FF0000FF' : 'FFFF0000', label);
    assert.equal(Boolean(cell.protection?.hidden), !edited, label);
  }
}

let transfers = 0,
  pairs = 0,
  componentChecks = 0;
for (const kind of ['row', 'worksheet', 'workbook']) {
  for (const [name, Library] of libraries) {
    const source = setup(Library);
    const copy = transfer(source, kind);
    assertLinkedComponents(copy, `${kind} ${name}`);
    componentChecks += componentNames.length;
    exerciseEdits(copy, `${kind} ${name}`);
    assert.equal(
      source.getWorksheet('One').getCell('A1').font.bold,
      true,
      `${kind} ${name}: source isolation`,
    );
    const saved = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const label = `${kind} ${name} -> ${readerName}`;
      const loaded = await new Reader.Workbook().xlsx.load(saved);
      checkSaved(loaded, kind, label);
      const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      checkSaved(again, kind, label + ' second save');
      pairs++;
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} component-sharing model transfers, ${componentChecks} shared component links, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
