#!/usr/bin/env node
// Compare the eight additional Excel error values across model and XLSX APIs.
// Usage: node test/compare-extended-errors.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const errors = [
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#UNKNOWN!',
  '#BUSY!',
  '#CONNECT!',
];
const directAddresses = errors.map((_, index) => `A${index + 1}`);
const formulaAddresses = errors.map((_, index) => `B${index + 1}`);

function populate(sheet) {
  errors.forEach((error, index) => {
    sheet.getCell(directAddresses[index]).value = { error };
    sheet.getCell(formulaAddresses[index]).value = { formula: '1+1', result: { error } };
  });
}

const name = (library) => (library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function check(book, label, edited = false) {
  const sheet = book.getWorksheet('Errors');
  errors.forEach((error, index) => {
    const direct = sheet.getCell(directAddresses[index]).value;
    const formula = sheet.getCell(formulaAddresses[index]).value;
    assert.equal(
      direct?.error,
      edited && index === 0 ? '#SPILL!' : error,
      `${label} ${directAddresses[index]}`,
    );
    assert.equal(
      formula?.result?.error,
      edited && index === 1 ? '#CALC!' : error,
      `${label} ${formulaAddresses[index]}`,
    );
    assert.equal(formula?.formula, '1+1', `${label} formula ${formulaAddresses[index]}`);
  });
}

function fresh(Library) {
  const book = new Library.Workbook();
  populate(book.addWorksheet('Errors'));
  return book;
}

async function streamBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Errors');
  populate(sheet);
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

let modelTransfers = 0,
  transfers = 0,
  secondSaves = 0,
  streamReads = 0;
async function roundTrip(bytes, label) {
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    check(loaded, `${label} -> ${name(Reader)}`);
    // Exercise edits on reloaded cells and preserve them on another save.
    loaded.getWorksheet('Errors').getCell('A1').value.error = '#SPILL!';
    loaded.getWorksheet('Errors').getCell('B2').result.error = '#CALC!';
    const second = await loaded.xlsx.writeBuffer();
    for (const Final of libraries) {
      const again = await new Final.Workbook().xlsx.load(second);
      check(again, `${label} -> ${name(Reader)} -> ${name(Final)} second save`, true);
      secondSaves++;
    }
    transfers++;
    const streamReader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
      entries: 'emit',
    });
    const seen = [];
    for await (const worksheet of streamReader) {
      for await (const row of worksheet) {
        seen.push(row.number);
        const error = errors[row.number - 1];
        assert.equal(
          row.getCell(1).value?.error,
          error,
          `${label} stream reader ${directAddresses[row.number - 1]}`,
        );
        assert.equal(row.getCell(2).value.formula, '1+1');
        // The ExcelJS streaming reader drops cached errors. Both document
        // readers and the ExcelTS streaming reader retain them.
        assert.deepEqual(
          row.getCell(2).value.result,
          Reader === ExcelJS ? undefined : { error },
          `${label} stream reader ${formulaAddresses[row.number - 1]}`,
        );
      }
    }
    assert.deepEqual(
      seen,
      errors.map((_, i) => i + 1),
    );
    streamReads++;
  }
}

if (!referenceOnly) {
  for (const kind of ['worksheet', 'workbook']) {
    for (const source of [
      fresh(ExcelJS),
      await new ExcelJS.Workbook().xlsx.load(await fresh(ExcelJS).xlsx.writeBuffer()),
    ]) {
      const target = new ExcelTS.Workbook();
      if (kind === 'workbook') target.model = structuredClone(source.model);
      else
        target.addWorksheet('Errors').model = structuredClone(source.getWorksheet('Errors').model);
      check(target, `ExcelJS ${kind} transfer`);
      const bytes = await target.xlsx.writeBuffer();
      await roundTrip(bytes, `ExcelJS ${kind} transfer`);
      modelTransfers++;
    }
  }
}

for (const Writer of libraries) {
  const csv = await new Writer.Workbook().csv.read(Readable.from([[...errors, '#N/A'].join(',')]));
  assert.deepEqual(csv.getRow(1).values.slice(1), [...errors, { error: '#N/A' }]);
  await roundTrip(await fresh(Writer).xlsx.writeBuffer(), `${name(Writer)} document`);
  await roundTrip(await streamBytes(Writer), `${name(Writer)} streaming writer`);
}
console.log(
  `Verified ${errors.length} additional errors across ${modelTransfers} model copies, ${transfers} document reads, ${secondSaves} second saves and ${streamReads} streaming reads.`,
);
