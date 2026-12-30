#!/usr/bin/env node
// Compare documented icon families through both XLSX writers and readers.
// Usage: node test/compare-icon-families.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const families = [
  '5Arrows',
  '5ArrowsGray',
  '5Boxes',
  '5Quarters',
  '5Rating',
  '4Arrows',
  '4ArrowsGray',
  '4Rating',
  '4RedToBlack',
  '4TrafficLights',
  'NoIcons',
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3Signs',
  '3Stars',
  '3Symbols',
  '3Symbols2',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Triangles',
];
function thresholds(name) {
  const count = name === 'NoIcons' ? 3 : Number(name[0]);
  return Array.from({ length: count }, (_, i) => ({
    type: 'percent',
    value: Math.round((i * 100) / count),
  }));
}
const groups = families.map((iconSet, index) => ({
  ref: `A${index * 10 + 1}:A${index * 10 + 8}`,
  rules: [{ type: 'iconSet', iconSet, cfvo: thresholds(iconSet), showValue: false, reverse: true }],
}));
// The README's spelling is an alias in ExcelJS. ExcelTS uses the standard name.
groups.push({
  ref: 'B1:B8',
  rules: [{ type: 'iconSet', iconSet: '3TrafficLights', cfvo: thresholds('3TrafficLights1') }],
});
groups.push({ ref: 'C1:C8', rules: [{ type: 'iconSet', cfvo: thresholds('3TrafficLights1') }] });

function check(book, reader, aliasVisible, exceljsStreamLoss) {
  // The ExcelJS streaming writer omits the three extension rules entirely.
  // Both readers must retain every other family, including after re-export.
  const actual = book.getWorksheet('Icons').conditionalFormattings;
  const expected = new Map(
    groups
      .filter(
        ({ rules }) =>
          !exceljsStreamLoss || !['5Boxes', '3Stars', '3Triangles'].includes(rules[0].iconSet),
      )
      .map(({ ref, rules }) => [ref, rules[0]]),
  );
  assert.equal(actual.length, expected.size);
  for (const { ref, rules } of actual) {
    assert.equal(rules.length, 1);
    const [rule] = rules;
    const input = expected.get(ref);
    assert.ok(expected.delete(ref), ref);
    const isDefault = !input.iconSet || input.iconSet === '3TrafficLights';
    const family = aliasVisible ? '3TrafficLights' : '3TrafficLights1';
    assert.equal(rule.type, 'iconSet');
    assert.equal(rule.iconSet, isDefault ? family : input.iconSet);
    assert.deepEqual(rule.cfvo, input.cfvo);
    assert.equal(rule.showValue, input.showValue ?? (reader === ExcelJS ? undefined : true));
    assert.equal(rule.reverse, input.reverse ?? (reader === ExcelJS ? undefined : false));
  }
}

async function write(Lib, streaming) {
  const book = streaming
    ? new Lib.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Lib.Workbook();
  const sheet = book.addWorksheet('Icons');
  for (let row = 1; row <= 8; row++) sheet.addRow([row, row, row]);
  const live = streaming ? sheet.conditionalFormatting : sheet.conditionalFormattings;
  for (const group of groups) {
    const source = structuredClone(group);
    sheet.addConditionalFormatting(source);
    assert.equal(live.at(-1), source);
    assert.deepEqual(source, group);
  }
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

let transfers = 0,
  secondSaves = 0;
for (const Writer of libraries)
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const streamLoss = Writer === ExcelJS && streaming;
      const aliasVisible = Writer === ExcelJS && Reader === ExcelJS;
      check(copy, Reader, aliasVisible, streamLoss);
      transfers++;
      const again = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        check(
          await new SecondReader.Workbook().xlsx.load(again),
          SecondReader,
          aliasVisible && SecondReader === ExcelJS,
          streamLoss,
        );
        secondSaves++;
      }
    }
  }
console.log(
  `Verified ${families.length} icon families, ${transfers} transfers and ${secondSaves} second reads`,
);
