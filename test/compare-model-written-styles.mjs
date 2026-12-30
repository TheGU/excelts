#!/usr/bin/env node
// Compare style models before and after ExcelJS writes XLSX bytes.
// Usage: node test/compare-model-written-styles.mjs /tmp/excelts-reference [--reference]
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
const formats = ['General', '0.00', '[Red]0.000;[Blue]-0.000'];

function setup(Library, format) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Styles');
  const shared = { numFmt: format, font: { bold: true } };
  sheet.addConditionalFormatting({
    ref: 'A1:A2',
    rules: [{ type: 'expression', formulae: ['A1>0'], style: shared }],
  });
  sheet.addTable({
    name: 'Items',
    ref: 'C1',
    columns: [
      { name: 'Qty', style: shared },
      { name: 'Other', style: { numFmt: format, font: { italic: true } } },
    ],
    rows: [
      [1, null],
      [2, null],
    ],
  });
  return book;
}

function codes(book) {
  const sheet = book.getWorksheet('Styles');
  const code = (style) => style?.numFmt?.formatCode ?? style?.numFmt ?? null;
  const table = sheet.getTable('Items');
  return [
    code(sheet.conditionalFormattings[0].rules[0].style),
    code(table.getColumn(0).style),
    code(table.getColumn(1).style),
  ];
}

function assign(source, Target, mode) {
  const copy = new Target.Workbook();
  if (mode === 'workbook') copy.model = structuredClone(source.model);
  else copy.addWorksheet('Styles').model = structuredClone(source.getWorksheet('Styles').model);
  return copy;
}

let transfers = 0,
  pairs = 0,
  saves = 0;
for (const [i, format] of formats.entries()) {
  const source = setup(ExcelJS, format);
  const styles = source.getWorksheet('Styles');
  const shared = styles.conditionalFormattings[0].rules[0].style;
  const original = [format, format, format];
  assert.deepEqual(codes(source), original);
  assert.equal(shared.numFmtId, undefined);
  const fresh = structuredClone(source.model);
  const bytes = await source.xlsx.writeBuffer();
  assert.deepEqual(codes(source), original);
  assert.equal(shared.numFmtId, [0, 2, 164][i]);
  assert.equal(styles.getTable('Items').getColumn(0).style, shared);
  const loaded = await new ExcelJS.Workbook().xlsx.load(bytes);
  // ExcelJS omits an explicit General when serializing differential formats.
  const stored = format === 'General' ? null : format;
  assert.deepEqual(codes(loaded), [stored, stored, stored]);
  if (ExcelTS) {
    for (const [input, expected] of [
      [fresh, original],
      [loaded.model, [stored, stored, stored]],
    ]) {
      const copy = new ExcelTS.Workbook();
      copy.model = structuredClone(input);
      assert.deepEqual(codes(copy), expected);
      transfers++;
    }
  }
  for (const [targetName, Target] of libraries) {
    for (const mode of ['workbook', 'worksheet']) {
      const copy = assign(source, Target, mode);
      const label = `${format} ${targetName} ${mode}`;
      assert.deepEqual(codes(copy), original, label);
      const rule = copy.getWorksheet('Styles').conditionalFormattings[0].rules[0];
      const table = copy.getWorksheet('Styles').getTable('Items');
      assert.equal(rule.style, table.getColumn(0).style, label);
      assert.notEqual(rule.style, table.getColumn(1).style, label);
      rule.style.font.italic = true;
      assert.equal(table.getColumn(0).style.font.italic, true, label);
      assert.equal(shared.font.italic, undefined, label);
      const output = await copy.xlsx.writeBuffer();
      const saved = Target === ExcelJS ? stored : format;
      for (const [readerName, Reader] of libraries) {
        const reread = await new Reader.Workbook().xlsx.load(output);
        // ExcelJS ignores standard dataDxfId, preserving only its own dxfId.
        const column = Target === ExcelTS && Reader === ExcelJS ? null : saved;
        assert.deepEqual(codes(reread), [saved, column, column], `${label} -> ${readerName}`);
        assert.equal(
          reread.getWorksheet('Styles').conditionalFormattings[0].rules[0].style.font.italic,
          true,
        );
        pairs++;
        const second = await new Target.Workbook().xlsx.load(await reread.xlsx.writeBuffer());
        // ExcelJS sends the loaded {id,formatCode} object to its string writer.
        const rewritten = Reader === ExcelJS && saved !== null ? '[object Object]' : saved;
        const secondColumn = Reader === Target ? rewritten : null;
        assert.deepEqual(
          codes(second),
          [rewritten, secondColumn, secondColumn],
          `${label} via ${readerName}`,
        );
        assert.equal(second.getWorksheet('Styles').getCell('C2').value, 1);
        saves++;
      }
      transfers++;
    }
  }
}
console.log(
  `Verified ${transfers} model assignments, ${pairs} XLSX reader/writer pairs and ${saves} second saves.`,
);
