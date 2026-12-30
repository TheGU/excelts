#!/usr/bin/env node
// Compare mutable conditional formatting across document and streaming XLSX transfers.
// Usage: node test/compare-conditional-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const style = () => ({
  font: { bold: true, color: { argb: 'FFFF0000' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } },
  border: { bottom: { style: 'thin', color: { argb: 'FF0000FF' } } },
  alignment: { horizontal: 'center' },
});
const group = () => ({
  ref: 'A1',
  rules: [
    { type: 'expression', formulae: ['A1>1'], style: style() },
    { type: 'expression', formulae: ['B1<0'], style: style() },
  ],
});

function assertStyle(actual, expected, label) {
  for (const key of ['font', 'fill', 'border', 'alignment'])
    assert.deepEqual(actual[key], expected[key], `${label}.${key}`);
}

function edit(state) {
  const sheet = state.sheet;
  const list = state.streaming ? sheet.conditionalFormatting : sheet.conditionalFormattings;
  assert.equal(list, state.list);
  const entry = list[0];
  assert.equal(entry, state.group, 'conditional formatting group identity');
  assert.equal(entry.rules[0], state.rule, 'conditional formatting rule identity');
  entry.ref = 'A1:A3';
  entry.rules[0].formulae[0] = 'A1>2';
  entry.rules[0].style.font.italic = true;
  assert.equal(entry.rules[1].style.font.italic, true);
  entry.rules.splice(1, 1);
  sheet.addRow([1]);
}

function makeBook(Lib, streaming) {
  const book = streaming
    ? new Lib.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Lib.Workbook();
  const sheet = book.addWorksheet('Rules');
  const entry = group();
  entry.rules[1].style = entry.rules[0].style;
  const key = streaming ? 'conditionalFormatting' : 'conditionalFormattings';
  const original = sheet[key];
  sheet.addConditionalFormatting(entry);
  sheet.addConditionalFormatting(group());
  assert.equal(original.length, 2);
  sheet.removeConditionalFormatting((item) => item === entry);
  const list = sheet[key];
  assert.notEqual(list, original);
  assert.equal(list.length, 1);
  const state = { book, sheet, list, group: entry, rule: entry.rules[0], streaming };
  edit(state);
  return state;
}

async function bytesOf(state) {
  if (state.streaming) {
    state.sheet.commit();
    assert.equal(state.rule.priority, 1);
    // A committed streaming sheet has detached its conditional formatting snapshot.
    state.group.ref = 'C1';
    state.rule.formulae[0] = 'A1>99';
    await state.book.commit();
    return state.book.stream.read();
  }
  const bytes = await state.book.xlsx.writeBuffer();
  assert.equal(state.rule.priority, 1);
  return bytes;
}

function assertEdited(book, expectedPriority) {
  const entries = book.getWorksheet('Rules').conditionalFormattings;
  assert.equal(entries.length, 1, 'removed rule stays filtered');
  const entry = entries[0];
  assert.equal(entry.ref, 'A1:A3');
  assert.equal(entry.rules.length, 1);
  const rule = entry.rules[0];
  assert.equal(rule.type, 'expression');
  assert.deepEqual(rule.formulae, ['A1>2']);
  assert.equal(rule.priority, expectedPriority);
  assertStyle(rule.style, { ...style(), font: { ...style().font, italic: true } }, 'rule.style');
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await bytesOf(makeBook(Writer, streaming));
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assertEdited(copy, 1);
      const entry = copy.getWorksheet('Rules').conditionalFormattings[0];
      entry.ref = 'A1:A4';
      entry.rules[0].formulae[0] = 'A1>3';
      entry.rules[0].style.font.name = 'Aptos';
      const savedAgain = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const finalBook = await new SecondReader.Workbook().xlsx.load(savedAgain);
        const final = finalBook.getWorksheet('Rules').conditionalFormattings[0];
        assert.equal(final.ref, 'A1:A4');
        assert.deepEqual(final.rules[0].formulae, ['A1>3']);
        assert.equal(final.rules[0].style.font.name, 'Aptos');
        assert.equal(final.rules[0].priority, 1);
      }
    }
  }
}

// Writers may store equivalent formats under one or several IDs. The ID in
// the actual worksheet determines whether edits must travel between rules.
for (const Writer of libraries) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Formats');
  for (const ref of ['A1', 'B1'])
    sheet.addConditionalFormatting({
      ref,
      rules: [{ type: 'expression', formulae: ['TRUE'], style: { font: { bold: true } } }],
    });
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
  const ids = Array.from(xml.matchAll(/dxfId="([0-9]+)"/g), (match) => match[1]);
  assert.equal(ids.length, 2);
  const shared = ids[0] === ids[1];
  for (const Reader of libraries) {
    const read = async () =>
      (await new Reader.Workbook().xlsx.load(bytes))
        .getWorksheet('Formats')
        .conditionalFormattings.map((g) => g.rules[0].style);
    const [a, b] = await read();
    assert.equal(a === b, shared);
    a.font.italic = true;
    assert.equal(b.font.italic, shared ? true : undefined);
    assert.equal((await read())[0].font.italic, undefined);
  }
}

// Explicit priorities are kept separate from the all-implicit allocation above.
for (const Lib of libraries) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Explicit');
  sheet.addConditionalFormatting({
    ref: 'A1:A2',
    rules: [{ type: 'expression', formulae: ['A1>0'], priority: 7, style: style() }],
  });
  const copy = await new Lib.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Explicit').conditionalFormattings[0].rules[0].priority, 7);
}

console.log(
  `Verified conditional formatting across ${libraries.length ** 2 * 2} writer-reader cases and ${libraries.length ** 3 * 2} second document saves; explicit priority remained 7`,
);
