#!/usr/bin/env node
// Compare row and column style links across structured model transfers.
// Usage: node test/compare-model-axis-styles.mjs /tmp/excelts-reference [--reference]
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

function setup(Library, styleMode) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('One');
  sheet.getColumn(1).width = 20;
  sheet.getCell('A1').value = 1;
  const shared = { font: { bold: true }, numFmt: '0%' };
  if (styleMode === 'whole-style') {
    sheet.getCell('A1').style = shared;
    sheet.getRow(1).style = shared;
    sheet.getColumn(1).style = shared;
  } else {
    sheet.getCell('A1').style = { ...shared };
    sheet.getRow(1).style = { ...shared };
    sheet.getColumn(1).style = { ...shared };
  }
  return book;
}

function transfer(book, kind, mode) {
  const source = book.getWorksheet('One');
  const model = structuredClone(
    kind === 'workbook' ? book.model : kind === 'worksheet' ? source.model : source.getRow(1).model,
  );
  const tab = kind === 'workbook' ? model.worksheets[0] : model;
  const row = kind === 'row' ? model : tab.rows[0];
  const style = row.cells[0].style;
  for (const axis of kind === 'row' ? [row] : [row, tab.cols[0]]) {
    assert.equal(axis.style === style, mode === 'whole-style');
    assert.equal(axis.style.font, style.font);
  }
  const result = new book.constructor();
  if (kind === 'workbook') result.model = model;
  else {
    const target = result.addWorksheet('One');
    if (kind === 'worksheet') target.model = model;
    else {
      target.getColumn(1).width = 20;
      target.getRow(1).model = model;
    }
  }
  return result;
}

function assertModel(book, kind, mode, label) {
  const sheet = book.getWorksheet('One');
  const cell = sheet.getCell('A1');
  const row = sheet.getRow(1);
  const column = sheet.getColumn(1);
  assert.equal(column.width, 20, `${label}: column width`);
  assert.equal(cell.value, 1, `${label}: cell value`);
  assert.equal(cell.font.bold, true, `${label}: cell font`);
  assert.equal(row.font.bold, true, `${label}: row font`);
  if (kind !== 'row') assert.equal(column.font.bold, true, `${label}: column font`);
  assert.equal(cell.numFmt, '0%', `${label}: cell numFmt`);
  // Row style assignment is intentionally independent in ExcelJS after restore.
  cell.font.italic = true;
  if (kind !== 'row')
    assert.equal(column.font.italic, true, `${label}: cell font edit reaches column`);
  assert.equal(row.font.italic, undefined, `${label}: row remains independent`);
  // The setters differ. compare-style-isolation.mjs covers them.
  cell.style.numFmt = '0.000';
  if (kind !== 'row')
    assert.equal(
      column.numFmt,
      mode === 'whole-style' ? '0.000' : '0%',
      `${label}: column numFmt link`,
    );
  assert.equal(row.numFmt, '0%', `${label}: row numFmt independence`);
  if (kind !== 'row') assert.equal(sheet.getColumn(1).number, 1, `${label}: column identity`);
}

let transfers = 0,
  pairs = 0;
for (const mode of ['whole-style', 'shared-font']) {
  for (const kind of ['row', 'worksheet', 'workbook']) {
    for (const [name, Library] of libraries) {
      const source = setup(Library, mode);
      const copy = transfer(source, kind, mode);
      assertModel(copy, kind, mode, `${kind} ${mode} ${name}`);
      assert.equal(
        source.getWorksheet('One').getCell('A1').font.italic,
        undefined,
        `${kind} ${name}: source isolation`,
      );
      const bytes = await copy.xlsx.writeBuffer();
      for (const [readerName, Reader] of libraries) {
        const label = `${kind} ${mode} ${name} -> ${readerName}`;
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        assert.equal(loaded.getWorksheet('One').getCell('A1').value, 1, `${label}: value`);
        assert.equal(loaded.getWorksheet('One').getColumn(1).width, 20, `${label}: width`);
        assert.equal(
          loaded.getWorksheet('One').getCell('A1').font.italic,
          true,
          `${label}: cell font`,
        );
        const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
        assert.equal(
          again.getWorksheet('One').getCell('A1').numFmt,
          '0.000',
          `${label}: second save numFmt`,
        );
        assert.equal(
          again.getWorksheet('One').getCell('A1').font.italic,
          true,
          `${label}: second save font`,
        );
        for (const roundTrip of [loaded, again]) {
          const sheet = roundTrip.getWorksheet('One');
          assert.equal(sheet.getRow(1).numFmt, '0%', label);
          assert.ok(!sheet.getRow(1).font.italic, label);
          if (kind !== 'row') {
            assert.equal(sheet.getColumn(1).font.italic, true, label);
            assert.equal(sheet.getColumn(1).numFmt, mode === 'whole-style' ? '0.000' : '0%', label);
          }
        }
        pairs++;
      }
      transfers++;
    }
  }
}
console.log(
  `Verified ${transfers} row, worksheet and workbook axis-style model transfers and ${pairs} XLSX reader/writer pairs with ${pairs} second saves.`,
);
