#!/usr/bin/env node
// Compare implicit and explicit `any` validations across XLSX transfers.
// Usage: node test/compare-validation-any.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function create(Writer, streaming, removal = false) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const sheet = book.addWorksheet('Rules');
  if (removal) {
    sheet.dataValidations.add('A1', { type: 'whole', operator: 'between', formulae: [1, 5] });
    sheet.dataValidations.add('C2', { type: 'whole', operator: 'between', formulae: [1, 5] });
    sheet.dataValidations.remove('C2');
  } else {
    sheet.getCell('A1').dataValidation = { prompt: 'Implicit any prompt', promptTitle: 'Hint' };
    sheet.getCell('C2').dataValidation = { type: 'any' };
    sheet.getCell('E4').dataValidation = { prompt: 'Prompt only' };
    sheet.getCell('G6').dataValidation = { type: 'any', prompt: 'Explicit hint', formulae: [] };
    sheet.getCell('I8').dataValidation = { formulae: [], prompt: 'Empty formula prompt' };
  }
  return { book, sheet, streaming };
}

async function write(state) {
  if (!state.streaming) return state.book.xlsx.writeBuffer();
  state.sheet.addRow(['snapshot']).commit();
  state.sheet.commit();
  await state.book.commit();
  return state.book.stream.read();
}

function inspectXml(bytes, removal = false) {
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  const records = [
    ...xml.matchAll(/<dataValidation\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataValidation>)/g),
  ];
  assert.equal(records.length, removal ? 2 : 5);
  for (const address of removal ? ['C2'] : ['A1', 'C2', 'E4', 'G6', 'I8']) {
    const record = records.find(([, attrs]) => attrs.includes(`sqref="${address}"`));
    assert.ok(record, address);
    assert.doesNotMatch(record[1], /\btype=/);
    assert.equal(record[2] ?? '', '');
  }
}

function check(sheet, removal = false) {
  if (removal) {
    assert.equal(sheet.getCell('A1').dataValidation.type, 'whole');
    assert.deepEqual(sheet.getCell('C2').dataValidation, { type: 'any' });
    return;
  }
  assert.deepEqual(sheet.getCell('A1').dataValidation, {
    type: 'any',
    promptTitle: 'Hint',
    prompt: 'Implicit any prompt',
  });
  assert.deepEqual(sheet.getCell('C2').dataValidation, { type: 'any' });
  assert.deepEqual(sheet.getCell('E4').dataValidation, { type: 'any', prompt: 'Prompt only' });
  assert.deepEqual(sheet.getCell('G6').dataValidation, { type: 'any', prompt: 'Explicit hint' });
  assert.deepEqual(sheet.getCell('I8').dataValidation, {
    type: 'any',
    prompt: 'Empty formula prompt',
  });
}

let transfers = 0;
let saves = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    for (const removal of [false, true]) {
      const bytes = await write(create(Writer, streaming, removal));
      inspectXml(bytes, removal);
      for (const Reader of libraries) {
        transfers++;
        const copy = await new Reader.Workbook().xlsx.load(bytes);
        check(copy.getWorksheet('Rules'), removal);
        const savedAgain = await copy.xlsx.writeBuffer();
        inspectXml(savedAgain, removal);
        for (const SecondReader of libraries) {
          saves++;
          const finalBook = await new SecondReader.Workbook().xlsx.load(savedAgain);
          check(finalBook.getWorksheet('Rules'), removal);
        }
      }
    }
  }
}

console.log(
  `Checked unrestricted validation and ExcelJS removal across ${transfers} transfers and ${saves} second saves`,
);
