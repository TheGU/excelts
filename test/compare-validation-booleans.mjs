#!/usr/bin/env node
// Compare boolean data-validation operands across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-validation-booleans.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const cases = [
  { address: 'A1', type: 'custom', formulae: [true] },
  { address: 'A2', type: 'custom', formulae: [false] },
  { address: 'A3', type: 'list', formulae: [true] },
  { address: 'A4', type: 'list', formulae: [false] },
];
const textOperands = cases.map(({ formulae }) => formulae.map(String));
const label = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function makeBook(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Validation');
  for (const { address, ...validation } of cases)
    sheet.getCell(address).dataValidation = structuredClone(validation);
  return book;
}

function checkBook(book, context, loaded = false) {
  for (const [index, { address, type, formulae }] of cases.entries()) {
    const validation = book.getWorksheet('Validation').getCell(address).dataValidation;
    assert.equal(validation.type, type, `${context} ${address} type`);
    assert.deepEqual(
      validation.formulae,
      loaded ? textOperands[index] : formulae,
      `${context} ${address} formulae`,
    );
  }
}

function checkValidationMap(map, context) {
  for (const { address, type, formulae } of cases) {
    const validation = map[address];
    assert.equal(validation.type, type, `${context} ${address} type`);
    assert.deepEqual(validation.formulae, formulae, `${context} ${address} formulae`);
  }
}

function checkXml(bytes, context) {
  const parts = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(parts['xl/worksheets/sheet1.xml']);
  const validations = [...xml.matchAll(/<dataValidation\b[^>]*>([\s\S]*?)<\/dataValidation>/g)];
  assert.equal(validations.length, cases.length, `${context}: validation count`);
  assert.deepEqual(
    validations.map(([, body]) =>
      [...body.matchAll(/<formula[12]>([^<]*)<\/formula[12]>/g)].map((m) => m[1]),
    ),
    textOperands,
    `${context}: lowercase boolean XML`,
  );
}

async function streamBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Validation');
  for (const { address, ...validation } of cases)
    sheet.getCell(address).dataValidation = structuredClone(validation);
  await book.commit();
  return book.stream.read();
}

let modelTransfers = 0;
let documentReads = 0;
let secondSaves = 0;
if (ExcelTS) {
  for (const Library of libraries) {
    for (const stage of ['fresh', 'written', 'reloaded']) {
      const original = makeBook(Library);
      const bytes = stage === 'fresh' ? undefined : await original.xlsx.writeBuffer();
      const source =
        stage === 'reloaded' ? await new Library.Workbook().xlsx.load(bytes) : original;
      checkBook(source, `${label(Library)} ${stage}`, stage === 'reloaded');
      const modelSource = source.model;
      if (stage !== 'reloaded')
        checkValidationMap(
          modelSource.worksheets[0].dataValidations,
          `${label(Library)} ${stage} model snapshot`,
        );
      for (const kind of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (kind === 'workbook') target.model = structuredClone(modelSource);
        else target.addWorksheet('Validation').model = structuredClone(modelSource.worksheets[0]);
        checkBook(target, `${label(Library)} ${stage} ${kind} import`, stage === 'reloaded');
        modelTransfers++;
      }
    }
  }
}

for (const Writer of libraries) {
  const outputs = [
    [`${label(Writer)} document`, await makeBook(Writer).xlsx.writeBuffer()],
    [`${label(Writer)} streaming`, await streamBytes(Writer)],
  ];
  for (const [source, bytes] of outputs) {
    checkXml(bytes, source);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      checkBook(loaded, `${source} -> ${label(Reader)}`, true);
      documentReads++;
      const saved = await loaded.xlsx.writeBuffer();
      checkXml(saved, `${source} -> ${label(Reader)} second save`);
      for (const Final of libraries) {
        const finalBook = await new Final.Workbook().xlsx.load(saved);
        checkBook(finalBook, `${source} -> ${label(Reader)} -> ${label(Final)}`, true);
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified boolean data-validation rules: ${modelTransfers} model transfers, ${documentReads} document reads, ${secondSaves} second saves.`,
);
