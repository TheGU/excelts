#!/usr/bin/env node
// Compare table column differential styles saved before committing a live edit.
// Usage: node test/compare-table-live-dxf.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const bold = { font: { bold: true }, numFmt: '0.00' };
const italic = { font: { italic: true }, numFmt: '0.000' };
const cases = [
  { name: 'replace', initial: bold, expected: italic },
  { name: 'assign', initial: undefined, expected: italic },
  { name: 'remove', initial: bold, expected: undefined },
  { name: 'change-format', initial: bold, expected: { font: { bold: true }, numFmt: '0.000' } },
];

function create(Library, scenario) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Sales');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'B2',
    headerRow: true,
    columns: [{ name: 'Name' }, { name: 'Qty', style: structuredClone(scenario.initial) }],
    rows: [['Pen', 2]],
  });
  // Keep the table header cell's ordinary style independent of any DXF.
  sheet.getCell('C2').font = { color: { argb: 'FFFF0000' } };
  // An inline data cell format must survive the live column edit as well.
  sheet.getCell('C3').numFmt = '0.0000';
  const column = table.getColumn(1);
  if (scenario.name === 'change-format') column.style.numFmt = '0.000';
  else column.style = structuredClone(scenario.expected);
  return workbook;
}

function normalized(style) {
  if (!style) return undefined;
  return {
    font: style.font ? { bold: style.font.bold, italic: style.font.italic } : undefined,
    numFmt: style.numFmt?.formatCode ?? style.numFmt,
  };
}

function assertStyle(actual, expected, label) {
  assert.deepEqual(normalized(actual), normalized(expected), label);
}

function inspectXml(bytes, scenario, label, standard) {
  const files = unzipSync(new Uint8Array(bytes));
  const tableXml = strFromU8(files['xl/tables/table1.xml']);
  const column = tableXml.match(/<tableColumn\b[^>]*name="Qty"[^>]*>/)?.[0];
  assert.ok(column, `${label}: target table column exists`);
  if (scenario.expected) {
    const attr = standard ? 'dataDxfId' : 'dxfId';
    assert.match(column, new RegExp(`\\b${attr}="\\d+"`), `${label}: DXF reference`);
  } else {
    assert.doesNotMatch(column, /\b(?:dataDxfId|dxfId)=/, `${label}: removed DXF reference`);
  }
  const stylesXml = strFromU8(files['xl/styles.xml']);
  const dxfs = Number(stylesXml.match(/<dxfs count="(\d+)"/)?.[1] ?? 0);
  assert.equal(dxfs, scenario.expected ? 1 : 0, `${label}: differential record count`);
}

for (const scenario of cases) {
  for (const Writer of libraries) {
    const workbook = create(Writer, scenario);
    const bytes = await workbook.xlsx.writeBuffer();
    const writerLabel = Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS';
    inspectXml(bytes, scenario, `${writerLabel} ${scenario.name}`, Writer === ExcelTS);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const sheet = loaded.getWorksheet('Sales');
      const table = sheet.getTable('Sales');
      // ExcelJS 4.4 ignores the standard dataDxfId spelling on import.
      const expected = Reader === ExcelJS && Writer === ExcelTS ? undefined : scenario.expected;
      assertStyle(
        table.getColumn(1).style,
        expected,
        `${writerLabel} to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'} ${scenario.name}: column style`,
      );
      assert.equal(
        sheet.getCell('C2').font?.color?.argb,
        'FFFF0000',
        `${writerLabel} ${scenario.name}: inline header style`,
      );
      assert.equal(
        sheet.getCell('C3').numFmt,
        '0.0000',
        `${writerLabel} ${scenario.name}: inline data format`,
      );
    }
  }
}

console.log(
  referenceOnly
    ? 'Verified ExcelJS live table column DXF edits and round trips (4 scenarios)'
    : 'Verified live table column DXF edits and round trips across 16 transfers (4 scenarios)',
);
