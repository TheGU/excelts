#!/usr/bin/env node
// Compare null formula results across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-null-formulas.mjs /tmp/excelts-reference [--reference]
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
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const name = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function populate(sheet, streaming = false) {
  sheet.getCell('A1').value = { formula: 'X1', result: null };
  for (const [column, results] of [
    ['B', [null, 0, false]],
    ['C', [1, null, false]],
  ]) {
    const first = column + '1';
    const ref = first + ':' + column + '3';
    if (streaming) {
      // ExcelJS streaming worksheets lack fillFormula. Assign the same group directly.
      sheet.getCell(first).value = { formula: 'X1', shareType: 'shared', ref, result: results[0] };
      for (const row of [2, 3])
        sheet.getCell(column + row).value = { sharedFormula: first, result: results[row - 1] };
    } else sheet.fillFormula(ref, 'X1', results);
  }
}

function checkLive(sheet, label) {
  const ordinary = sheet.getCell('A1');
  assert.equal(ordinary.result, null, `${label} ordinary result`);
  assert.equal(ordinary.effectiveType, ExcelJS.ValueType.Null, `${label} ordinary effective type`);
  assert.equal(Object.hasOwn(ordinary.value, 'result'), false, `${label} value omits null result`);
  assert.equal(ordinary.model.result, null, `${label} ordinary model result`);
  for (const address of ['B1', 'C2']) {
    const cell = sheet.getCell(address);
    assert.equal(cell.result, null, `${label} ${address} result`);
    assert.equal(cell.effectiveType, ordinary.effectiveType, `${label} ${address} effective type`);
    assert.equal(
      Object.hasOwn(cell.value, 'result'),
      false,
      `${label} ${address} value omits null result`,
    );
    assert.equal(cell.model.result, null, `${label} ${address} model result`);
  }
  assert.equal(sheet.getCell('B1').value.shareType, 'shared', `${label} shared master`);
  assert.equal(sheet.getCell('B2').value.sharedFormula, 'B1', `${label} shared follower`);
  assert.equal(sheet.getCell('B2').result, 0, `${label} zero control`);
  assert.equal(sheet.getCell('B3').result, false, `${label} false control`);
  assert.equal(sheet.getCell('C3').result, false, `${label} false control after null follower`);
}

function checkReloaded(sheet, label) {
  for (const address of ['A1', 'B1', 'C2']) {
    const cell = sheet.getCell(address);
    assert.equal(cell.formula, address === 'C2' ? 'X2' : 'X1', label);
    assert.equal(cell.result, undefined, `${label} ${address} reload result`);
    assert.equal(
      Object.hasOwn(cell.model, 'result'),
      false,
      `${label} ${address} reload model omits result`,
    );
  }
  assert.equal(sheet.getCell('B2').result, 0, label);
  assert.equal(sheet.getCell('B3').result, false, label);
  assert.equal(sheet.getCell('C3').result, false, label);
}

function fresh(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Formulas');
  populate(sheet);
  checkLive(sheet, `${name(Library)} fresh`);
  return book;
}

async function streamBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Formulas');
  populate(sheet, true);
  checkLive(sheet, name(Library));
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

let modelTransfers = 0;
let documentReads = 0;
let streamingReads = 0;
let secondSaves = 0;
if (!referenceOnly) {
  for (const Library of libraries) {
    const original = fresh(Library);
    let bytes;
    for (const stage of ['fresh', 'written', 'reloaded']) {
      if (stage === 'written') bytes = await original.xlsx.writeBuffer();
      const source =
        stage === 'reloaded' ? await new Library.Workbook().xlsx.load(bytes) : original;
      for (const kind of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (kind === 'workbook') target.model = structuredClone(source.model);
        else
          target.addWorksheet('Formulas').model = structuredClone(
            source.getWorksheet('Formulas').model,
          );
        const check = stage === 'reloaded' ? checkReloaded : checkLive;
        check(target.getWorksheet('Formulas'), `${name(Library)} ${stage} ${kind} transfer`);
        modelTransfers++;
      }
    }
  }
}

for (const Writer of libraries) {
  for (const [source, bytes] of [
    [`${name(Writer)} document`, await fresh(Writer).xlsx.writeBuffer()],
    [`${name(Writer)} streaming`, await streamBytes(Writer)],
  ]) {
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      checkReloaded(loaded.getWorksheet('Formulas'), `${source} -> ${name(Reader)}`);
      if (source.endsWith('streaming')) streamingReads++;
      else documentReads++;
      const saved = await loaded.xlsx.writeBuffer();
      for (const Final of libraries) {
        const again = await new Final.Workbook().xlsx.load(saved);
        checkReloaded(
          again.getWorksheet('Formulas'),
          `${source} -> ${name(Reader)} -> ${name(Final)} second save`,
        );
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified null formula results: ${modelTransfers} model transfers, ${documentReads} document writer reads, ${streamingReads} streaming writer reads, ${secondSaves} second saves.`,
);
