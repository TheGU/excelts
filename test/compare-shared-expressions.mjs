#!/usr/bin/env node
// Compare explicit expressions on shared formula followers across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-shared-expressions.mjs /tmp/excelts-reference [--reference]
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
const FormulaType = ExcelJS.FormulaType;

function valueFor(address) {
  return {
    B1: { formula: 'A1+1', shareType: 'shared', ref: 'B1:B3', result: 3 },
    B2: { sharedFormula: 'B1', formula: 'A2+1', result: 4 },
    B3: { sharedFormula: 'B1', formula: 'Z1+9', result: 4 },
    C1: { formula: 'A1*2', shareType: 'shared', ref: 'C1:C3', result: 2 },
    C2: { sharedFormula: 'C1', result: 4 },
    C3: { sharedFormula: 'C1', result: 6 },
  }[address];
}

function populate(sheet, streaming = false) {
  if (streaming) {
    // Streaming sheets do not provide fillFormula; declare each valid group explicitly.
    for (const address of ['B1', 'B2', 'B3', 'C1', 'C2', 'C3'])
      sheet.getCell(address).value = valueFor(address);
  } else {
    sheet.getCell('B1').value = valueFor('B1');
    sheet.getCell('B2').value = valueFor('B2');
    sheet.getCell('B3').value = valueFor('B3');
    sheet.fillFormula('C1:C3', 'A1*2', [2, 4, 6]);
    // The explicit expression can also become a master. Only D3 relies on translation.
    sheet.getCell('D2').value = { sharedFormula: 'D1', formula: 'Z2+9', result: 11 };
    sheet.getCell('D3').value = { sharedFormula: 'D2', result: 12 };
  }
}

function checkLive(sheet, label, streaming = false) {
  for (const [address, expectedFormula] of [
    ['B1', 'A1+1'],
    ['B2', 'A2+1'],
    ['B3', 'Z1+9'],
  ]) {
    const cell = sheet.getCell(address);
    assert.equal(cell.formula, expectedFormula, `${label} ${address} formula`);
    assert.equal(cell.value.formula, expectedFormula, `${label} ${address} value formula`);
    assert.equal(cell.formulaType, FormulaType.Master, `${label} ${address} formula type`);
    assert.equal(cell.result, address === 'B1' ? 3 : 4, `${label} ${address} result`);
  }
  assert.equal(
    sheet.getCell('B2').value.sharedFormula,
    'B1',
    `${label} same translated expression keeps link`,
  );
  assert.equal(
    sheet.getCell('B3').value.sharedFormula,
    'B1',
    `${label} differing expression keeps link`,
  );
  assert.equal(sheet.getCell('C1').value.shareType, 'shared', `${label} declared group master`);
  assert.equal(sheet.getCell('C2').value.sharedFormula, 'C1', `${label} ordinary linked follower`);
  if (!streaming) {
    assert.equal(sheet.getCell('D2').formulaType, FormulaType.Master, label);
    assert.equal(sheet.getCell('D2').value.sharedFormula, 'D1', label);
    assert.equal(sheet.getCell('D3').formula, 'Z3+9', label);
    assert.equal(sheet.getCell('C2').formula, 'A2*2', `${label} ordinary translated formula`);
    assert.equal(
      sheet.getCell('C2').formulaType,
      FormulaType.Shared,
      `${label} ordinary follower type`,
    );
  }
  assert.equal(sheet.getCell('C2').result, 4, `${label} ordinary follower result`);
  assert.equal(sheet.getCell('B1').model.formula, 'A1+1', `${label} model master expression`);
  assert.equal(
    sheet.getCell('B2').model.formula,
    'A2+1',
    `${label} model explicit follower expression`,
  );
  assert.equal(
    sheet.getCell('B3').model.formula,
    'Z1+9',
    `${label} model differing follower expression`,
  );
}

function checkReloaded(sheet, label, streaming = false) {
  if (!streaming) {
    assert.equal(sheet.getCell('D2').value.ref, 'D2:D3', label);
    assert.equal(sheet.getCell('D2').value.sharedFormula, undefined, label);
    assert.equal(sheet.getCell('D3').formula, 'Z3+9', label);
  }
  for (const [address, expectedFormula] of [
    ['B1', 'A1+1'],
    ['B2', 'A2+1'],
    ['B3', 'Z1+9'],
  ]) {
    const cell = sheet.getCell(address);
    assert.equal(cell.formula, expectedFormula, `${label} ${address} formula`);
    assert.equal(cell.result, address === 'B1' ? 3 : 4, `${label} ${address} result`);
    assert.equal(cell.value.sharedFormula, undefined, `${label} ${address} has no shared link`);
    assert.equal(cell.value.formula, expectedFormula, `${label} ${address} value formula`);
    assert.equal(cell.formulaType, FormulaType.Master, `${label} ${address} formula type`);
  }
  assert.equal(sheet.getCell('C2').formula, 'A2*2', `${label} ordinary follower formula`);
  assert.equal(
    sheet.getCell('C2').formulaType,
    FormulaType.Shared,
    `${label} expanded follower type`,
  );
  assert.equal(sheet.getCell('C2').result, 4, `${label} ordinary follower result`);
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
  checkLive(sheet, `${name(Library)} streaming fresh`, true);
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

let modelTransfers = 0;
let documentReads = 0;
let streamingReads = 0;
let secondSaves = 0;
if (!referenceOnly) {
  const original = fresh(ExcelJS);
  let bytes;
  for (const stage of ['fresh', 'written', 'reloaded']) {
    if (stage === 'written') bytes = await original.xlsx.writeBuffer();
    const source = stage === 'reloaded' ? await new ExcelJS.Workbook().xlsx.load(bytes) : original;
    for (const kind of ['worksheet', 'workbook']) {
      const target = new ExcelTS.Workbook();
      if (kind === 'workbook') target.model = structuredClone(source.model);
      else
        target.addWorksheet('Formulas').model = structuredClone(
          source.getWorksheet('Formulas').model,
        );
      const check = stage === 'reloaded' ? checkReloaded : checkLive;
      check(target.getWorksheet('Formulas'), `ExcelJS ${stage} ${kind} model transfer`);
      modelTransfers++;
    }
  }
}

for (const Writer of libraries) {
  for (const [source, bytes] of [
    [`${name(Writer)} document`, await fresh(Writer).xlsx.writeBuffer()],
    [`${name(Writer)} streaming`, await streamBytes(Writer)],
  ]) {
    const streaming = source.endsWith('streaming');
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      checkReloaded(loaded.getWorksheet('Formulas'), `${source} -> ${name(Reader)}`, streaming);
      if (streaming) streamingReads++;
      else documentReads++;
      const saved = await loaded.xlsx.writeBuffer();
      for (const Final of libraries) {
        const again = await new Final.Workbook().xlsx.load(saved);
        checkReloaded(
          again.getWorksheet('Formulas'),
          `${source} -> ${name(Reader)} -> ${name(Final)} second save`,
          streaming,
        );
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified shared follower expressions: ${modelTransfers} model transfers, ${documentReads} document writer reads, ${streamingReads} streaming writer reads, ${secondSaves} second saves.`,
);
