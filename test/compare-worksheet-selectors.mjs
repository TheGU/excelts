#!/usr/bin/env node
// Compare worksheet selector behavior with ExcelJS 4.4.0.
// Usage: node test/compare-worksheet-selectors.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const invalidSelectors = [null, true, {}, []];

function create(Lib) {
  const workbook = new Lib.Workbook();
  const first = workbook.addWorksheet('First');
  const second = workbook.addWorksheet('Second');
  first.getCell('A1').value = 'first data';
  second.getCell('A1').value = 'second data';
  return { workbook, first, second };
}

function checkContents(workbook, label) {
  assert.deepEqual(
    workbook.worksheets.map((sheet) => sheet.name),
    ['First', 'Second'],
    label,
  );
  assert.equal(workbook.getWorksheet('First').getCell('A1').value, 'first data', label);
  assert.equal(workbook.getWorksheet('Second').getCell('A1').value, 'second data', label);
}

let invalidLookups = 0;
let preservedRemovals = 0;
let transfers = 0;
let secondReads = 0;
for (const Lib of libraries) {
  const label = Lib === ExcelJS ? 'ExcelJS' : 'ExcelTS';
  const { workbook, first, second } = create(Lib);
  assert.equal(workbook.getWorksheet(), first, `${label}: omitted selector`);
  assert.equal(workbook.getWorksheet(undefined), first, `${label}: undefined selector`);
  assert.equal(workbook.getWorksheet(1), first, `${label}: numeric ID`);
  assert.equal(workbook.getWorksheet(2), second, `${label}: numeric ID`);
  assert.equal(workbook.getWorksheet('First'), first, `${label}: exact name`);
  assert.equal(workbook.getWorksheet('Second'), second, `${label}: exact name`);
  for (const selector of invalidSelectors) {
    assert.equal(workbook.getWorksheet(selector), undefined, `${label}: invalid lookup`);
    invalidLookups++;
  }

  // An explicit undefined still requests the default worksheet at runtime.
  workbook.removeWorksheet(undefined);
  assert.equal(workbook.getWorksheet(), second);
  assert.equal(workbook.getWorksheet('First'), undefined);

  for (const selector of invalidSelectors) {
    const removed = create(Lib).workbook;
    removed.removeWorksheet(selector);
    checkContents(removed, `${label}: invalid removal ${String(selector)}`);
    preservedRemovals++;
    const bytes = await removed.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      checkContents(copy, `${label}: XLSX transfer`);
      transfers++;
      const secondBytes = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        checkContents(
          await new SecondReader.Workbook().xlsx.load(secondBytes),
          `${label}: second read`,
        );
        secondReads++;
      }
    }
  }

  const writer = new Lib.stream.xlsx.WorkbookWriter({ stream: new PassThrough() });
  writer.stream.resume();
  const streamed = writer.addWorksheet('Streaming');
  for (const selector of invalidSelectors) {
    assert.equal(writer.getWorksheet(selector), undefined, `${label}: streaming invalid lookup`);
    invalidLookups++;
  }
  assert.equal(writer.getWorksheet('Streaming'), streamed, `${label}: streaming name`);
  await writer.commit();
}

console.log(
  `Verified ${invalidLookups} invalid lookups, ${preservedRemovals} preserved removals, ${transfers} XLSX transfers and ${secondReads} second reads`,
);
