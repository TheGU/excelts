#!/usr/bin/env node
// Compare conditional formatting removal across ExcelJS and ExcelTS.
// Usage: node test/compare-conditional-filters.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const refPath = process.argv[2];
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = await import('@thegu/excelts');
const libraries = [ExcelJS, ExcelTS];

const group = (ref, formulae) => ({
  ref,
  rules: [{ type: 'expression', formulae: [formulae], style: { font: { bold: true } } }],
});
const keyFor = (streaming) => (streaming ? 'conditionalFormatting' : 'conditionalFormattings');

function exerciseRemoval(Lib, streaming) {
  const book = streaming
    ? new Lib.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Lib.Workbook();
  const sheet = book.addWorksheet('Rules');
  const key = keyFor(streaming);
  const first = group('A1', 'A1>0');
  const keep = group('B1:B3', 'B1<4');
  const last = group('C1', 'C1=9');
  sheet.addConditionalFormatting(first);
  sheet.addConditionalFormatting(keep);
  sheet.addConditionalFormatting(last);

  const original = sheet[key];
  const visited = [];
  sheet.removeConditionalFormatting((item, index, array) => {
    assert.equal(array, original, 'predicate receives original array');
    visited.push([item, index]);
    return item === keep ? 'keep' : 0;
  });
  assert.deepEqual(visited, [
    [first, 0],
    [keep, 1],
    [last, 2],
  ]);
  const filtered = sheet[key];
  assert.notEqual(filtered, original, 'successful predicate replaces the array');
  assert.deepEqual(filtered, [keep]);
  assert.equal(filtered[0], keep, 'retained group identity');

  sheet.addConditionalFormatting(last);
  const beforeSplice = sheet[key];
  sheet.removeConditionalFormatting(1);
  assert.equal(sheet[key], beforeSplice, 'numeric removal mutates the current array');
  assert.deepEqual(sheet[key], [keep]);

  sheet.addConditionalFormatting(last);
  const beforeThrow = sheet[key];
  const thrown = new Error('predicate failed');
  assert.throws(
    () =>
      sheet.removeConditionalFormatting((item) => {
        if (item === last) throw thrown;
        return true;
      }),
    (error) => error === thrown,
  );
  assert.equal(sheet[key], beforeThrow, 'throw leaves existing array in place');
  assert.deepEqual(sheet[key], [keep, last]);
  sheet.removeConditionalFormatting(null);
  assert.deepEqual(sheet[key], [], 'null clears all groups');

  sheet.addConditionalFormatting(first);
  sheet.addConditionalFormatting(keep);
  sheet.addConditionalFormatting(last);
  const beforeFinalFilter = sheet[key];
  sheet.removeConditionalFormatting((item, index, array) => {
    assert.equal(array, beforeFinalFilter);
    return Number(index === 1);
  });
  const remaining = sheet[key];
  assert.notEqual(remaining, beforeFinalFilter);
  assert.deepEqual(remaining, [keep]);
  return { book, sheet, streaming };
}

async function save(state) {
  if (!state.streaming) return state.book.xlsx.writeBuffer();
  state.sheet.commit();
  await state.book.commit();
  return state.book.stream.read();
}

function assertGroup(book) {
  const entries = book.getWorksheet('Rules').conditionalFormattings;
  assert.equal(entries.length, 1);
  assert.equal(entries[0].ref, 'B1:B3');
  assert.equal(entries[0].rules[0].type, 'expression');
  assert.deepEqual(entries[0].rules[0].formulae, ['B1<4']);
  assert.equal(entries[0].rules[0].priority, 1);
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await save(exerciseRemoval(Writer, streaming));
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assertGroup(copy);
      const entry = copy.getWorksheet('Rules').conditionalFormattings[0];
      entry.ref = 'D1:D4';
      entry.rules[0].formulae[0] = 'D1>12';
      const secondSave = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const finalBook = await new SecondReader.Workbook().xlsx.load(secondSave);
        const finalGroups = finalBook.getWorksheet('Rules').conditionalFormattings;
        assert.equal(finalGroups.length, 1);
        const [final] = finalGroups;
        assert.equal(final.ref, 'D1:D4');
        assert.deepEqual(final.rules[0].formulae, ['D1>12']);
        assert.equal(final.rules[0].priority, 1);
      }
    }
  }
}

console.log(
  `Verified conditional filter semantics and ${libraries.length ** 2 * 2} writer-reader cases with ${libraries.length ** 3 * 2} second-save cases`,
);
