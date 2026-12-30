#!/usr/bin/env node
// Usage: node test/compare-conditional-style-model.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = process.argv.includes('--reference')
  ? null
  : (await import('@thegu/excelts')).default;
const libs = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function setup(Library) {
  const book = new Library.Workbook();
  const styles = book.addWorksheet('Styles');
  const rules = book.addWorksheet('Rules');
  styles.getCell('A2').value = 'row style';
  const shared = { font: { bold: true, color: { argb: 'FF102030' } } };
  styles.getCell('C1').style = shared;
  rules.addConditionalFormatting({
    ref: 'B2',
    rules: [{ type: 'expression', formulae: ['A1>0'], style: shared }],
  });

  const fontOnly = { font: { bold: true, color: { argb: 'FF112233' } } };
  styles.getCell('D1').style = { font: fontOnly.font };
  rules.addConditionalFormatting({
    ref: 'C2',
    rules: [{ type: 'expression', formulae: ['A1>0'], style: { font: fontOnly.font } }],
  });

  const colorOnly = { font: { bold: true, color: { argb: 'FF445566' } } };
  styles.getCell('E1').style = { font: { bold: true, color: colorOnly.font.color } };
  rules.addConditionalFormatting({
    ref: 'D2',
    rules: [
      {
        type: 'expression',
        formulae: ['A1>0'],
        style: { font: { bold: true, color: colorOnly.font.color } },
      },
    ],
  });

  styles.getColumn(6).style = shared;
  styles.getRow(2).style = shared;
  return book;
}

function rule(sheet, address) {
  return sheet.conditionalFormattings.find((entry) => entry.ref === address).rules[0];
}

function verify(book, edited, label) {
  const styles = book.getWorksheet('Styles');
  const rules = book.getWorksheet('Rules');
  const cell = styles.getCell('C1');
  const full = rule(rules, 'B2');
  const fontCell = styles.getCell('D1');
  const fontRule = rule(rules, 'C2');
  const colorCell = styles.getCell('E1');
  const colorRule = rule(rules, 'D2');
  const expectedFont = {
    bold: true,
    ...(edited ? { italic: true } : {}),
    color: { argb: edited ? 'FF778899' : 'FF102030' },
  };
  assert.deepEqual(cell.font, expectedFont, `${label}: cell style`);
  assert.deepEqual(full.style.font, expectedFont, `${label}: conditional style`);
  assert.deepEqual(
    fontCell.font,
    { bold: true, color: { argb: edited ? 'FFABCDEF' : 'FF112233' } },
    `${label}: font-only cell`,
  );
  assert.deepEqual(fontRule.style.font, fontCell.font, `${label}: font-only rule`);
  assert.deepEqual(
    colorCell.font,
    { bold: true, color: { argb: edited ? 'FF010203' : 'FF445566' } },
    `${label}: color-only cell`,
  );
  assert.deepEqual(colorRule.style.font, colorCell.font, `${label}: color-only rule`);
  assert.deepEqual(
    styles.getColumn(6).style.font,
    edited ? expectedFont : { bold: true, color: { argb: 'FF102030' } },
    `${label}: column style`,
  );
  assert.deepEqual(
    styles.getRow(2).style.font,
    { bold: true, color: { argb: 'FF102030' } },
    `${label}: row style`,
  );
  return { cell, full, fontCell, fontRule, colorCell, colorRule };
}

let transfers = 0;
let pairs = 0;
for (const [name, Library] of libs) {
  const source = setup(Library);
  const copy = new Library.Workbook();
  copy.model = structuredClone(source.model);
  const owners = verify(copy, false, `${name} restored`);
  assert.equal(owners.cell.style, owners.full.style, `${name}: full cross-tab style`);
  assert.equal(owners.fontCell.style.font, owners.fontRule.style.font, `${name}: shared font`);
  assert.notEqual(
    owners.fontCell.style,
    owners.fontRule.style,
    `${name}: distinct font-only styles`,
  );
  assert.equal(
    owners.colorCell.style.font.color,
    owners.colorRule.style.font.color,
    `${name}: shared color`,
  );
  assert.notEqual(
    owners.colorCell.style.font,
    owners.colorRule.style.font,
    `${name}: distinct color-only fonts`,
  );

  owners.cell.font.italic = true;
  owners.full.style.font.color = { argb: 'FF778899' };
  owners.fontCell.font.color = { argb: 'FFABCDEF' };
  owners.colorRule.style.font.color.argb = 'FF010203';
  verify(copy, true, `${name} edited`);
  verify(source, false, `${name} source`);

  const bytes = await copy.xlsx.writeBuffer();
  for (const [readerName, Reader] of libs) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    verify(loaded, true, `${name} -> ${readerName}`);
    const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
    verify(again, true, `${name} -> ${readerName} second save`);
    pairs++;
  }
  transfers++;
}
console.log(
  `Verified ${transfers} conditional-style model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
