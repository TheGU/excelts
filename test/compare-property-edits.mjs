#!/usr/bin/env node
// Compare editable worksheet properties with ExcelJS 4.4.0.
// Usage: node test/compare-property-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const initial = {
  defaultRowHeight: 18,
  defaultColWidth: 9,
  tabColor: { argb: 'FF123456' },
  outlineProperties: { summaryBelow: false, summaryRight: true },
};
const edited = {
  defaultRowHeight: 27,
  defaultColWidth: 14,
  tabColor: { argb: 'FFABCDEF' },
  outlineProperties: { summaryBelow: true, summaryRight: false },
};
const createdEdit = {
  ...edited,
  outlineProperties: { summaryBelow: edited.outlineProperties.summaryBelow, summaryRight: true },
};
const assignedEdit = {
  ...edited,
  outlineProperties: { summaryBelow: false, summaryRight: edited.outlineProperties.summaryRight },
};
const streamDefaults = {
  defaultRowHeight: 15,
  defaultColWidth: undefined,
  tabColor: undefined,
  outlineProperties: undefined,
};

function check(sheet, expected, label) {
  for (const [key, value] of Object.entries(expected))
    assert.deepEqual(sheet.properties[key], value, `${label}.${key}`);
}

async function make(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const options = { properties: structuredClone(initial) };
  const sheet = book.addWorksheet('Created', options);
  assert.notEqual(sheet.properties, options.properties, 'top level properties are copied');
  assert.equal(
    sheet.properties.tabColor,
    options.properties.tabColor,
    'tab color identity is shared',
  );
  assert.equal(
    sheet.properties.outlineProperties,
    options.properties.outlineProperties,
    'outline identity is shared',
  );
  options.properties.tabColor.argb = edited.tabColor.argb;
  options.properties.outlineProperties.summaryBelow = edited.outlineProperties.summaryBelow;
  sheet.properties.defaultRowHeight = edited.defaultRowHeight;
  sheet.properties.defaultColWidth = edited.defaultColWidth;

  const assigned = book.addWorksheet('Assigned');
  const record = structuredClone(initial);
  assigned.properties = record;
  assert.equal(assigned.properties, record, 'direct assignment retains identity');
  record.tabColor.argb = edited.tabColor.argb;
  record.outlineProperties.summaryRight = edited.outlineProperties.summaryRight;
  record.defaultRowHeight = edited.defaultRowHeight;
  record.defaultColWidth = edited.defaultColWidth;
  for (const target of [sheet, assigned]) target.addRow(['value']);
  if (streaming) await book.commit();
  return streaming ? book.stream.read() : book.xlsx.writeBuffer();
}

let transfers = 0;
let secondSaves = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await make(Writer, streaming);
    const createdExpected = streaming ? initial : createdEdit;
    const assignedExpected = streaming ? streamDefaults : assignedEdit;
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      check(loaded.getWorksheet('Created'), createdExpected, 'created properties');
      check(loaded.getWorksheet('Assigned'), assignedExpected, 'assigned properties');
      const imported = loaded.getWorksheet('Created');
      imported.properties.tabColor.argb = 'FF336699';
      imported.properties.outlineProperties.summaryRight = false;
      const savedProperties = {
        ...createdExpected,
        tabColor: { argb: 'FF336699' },
        outlineProperties: { ...createdExpected.outlineProperties, summaryRight: false },
      };
      const second = await loaded.xlsx.writeBuffer();
      for (const NextReader of libraries) {
        const again = await new NextReader.Workbook().xlsx.load(second);
        check(again.getWorksheet('Created'), savedProperties, 'created second save');
        check(again.getWorksheet('Assigned'), assignedExpected, 'assigned second save');
        secondSaves++;
      }
      transfers++;
    }
  }
}
console.log(`Verified ${transfers} worksheet property transfers and ${secondSaves} second saves`);
