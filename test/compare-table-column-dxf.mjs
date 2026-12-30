#!/usr/bin/env node
// Compare differential styles on table columns and edits after import.
// Usage: node test/compare-table-column-dxf.mjs /tmp/excelts-reference [--reference]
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

function create(Library) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Sales');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'B2',
    headerRow: true,
    columns: [{ name: 'Name' }, { name: 'Qty', style: { font: { bold: true }, numFmt: '0.00' } }],
    rows: [['Pen', 2]],
  });
  table.commit();
  sheet.getCell('C3').font = { italic: true };
  sheet.getCell('C3').numFmt = '0.000';
  return workbook;
}

function assertColumn(sheet, label, reader, legacy, edited = false) {
  const table = sheet.getTable('Sales');
  assert.ok(table, `${label}: table exists`);
  const style = table.getColumn(1).style;
  if (reader === ExcelJS && !legacy) {
    // ExcelJS 4.4 only reads its own nonstandard dxfId spelling.
    assert.equal(style, undefined, label);
  } else {
    assert.ok(style, `${label}: Qty column style exists`);
    assert.equal(style.font?.bold, true, `${label}: Qty font bold`);
    assert.equal(reader === ExcelJS ? style.numFmt?.formatCode : style.numFmt, '0.00', label);
  }
  const old = sheet.getCell('C3');
  assert.equal(edited ? old.font.bold : old.font.italic, true, label);
  assert.equal(old.numFmt, edited ? '0.00' : '0.000', label);
}

function assertXml(bytes, label, standard) {
  const files = unzipSync(new Uint8Array(bytes));
  const tableXml = strFromU8(files['xl/tables/table1.xml']);
  if (standard) assert.doesNotMatch(tableXml, / dxfId=/);
  const attr = standard ? 'dataDxfId' : 'dxfId';
  assert.match(
    tableXml,
    new RegExp(`<tableColumn[^>]*name="Qty"[^>]*${attr}="0"`),
    `${label}: column DXF reference`,
  );
  const stylesXml = strFromU8(files['xl/styles.xml']);
  assert.match(
    stylesXml,
    /<dxfs count="1">[\s\S]*?<dxf>[\s\S]*?<b\/>[\s\S]*?<numFmt numFmtId="[0-9]+" formatCode="0\.00"/,
    `${label}: differential style record`,
  );
}

let cases = 0;
for (const Writer of libraries) {
  const workbook = create(Writer);
  const initial = await workbook.xlsx.writeBuffer();
  assertXml(initial, `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} initial`, Writer === ExcelTS);
  for (const Reader of libraries) {
    const label = `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`;
    const loaded = await new Reader.Workbook().xlsx.load(initial);
    const sheet = loaded.getWorksheet('Sales');
    assertColumn(sheet, `${label} loaded`, Reader, Writer === ExcelJS);
    if (!ExcelTS || Reader !== ExcelTS) continue;
    const table = sheet.getTable('Sales');
    table.commit();
    assertColumn(sheet, label, Reader, Writer === ExcelJS);
    table.addRow(['Pencil', 3]);
    table.commit();
    assertColumn(sheet, `${label} edited`, Reader, false, true);
    assert.equal(sheet.getCell('C4').value, 3, `${label}: appended value`);
    assert.equal(sheet.getCell('C4').font.bold, true, `${label}: appended bold`);
    assert.equal(sheet.getCell('C4').numFmt, '0.00', `${label}: appended number format`);
    const edited = await loaded.xlsx.writeBuffer();
    assertXml(edited, `${label} edited save`, Reader === ExcelTS);
    for (const SecondReader of libraries) {
      const second = await new SecondReader.Workbook().xlsx.load(edited);
      const secondSheet = second.getWorksheet('Sales');
      assertColumn(secondSheet, `${label} second read`, SecondReader, false, true);
      assert.equal(
        secondSheet.getCell('C4').font.bold,
        true,
        `${label}: second read appended bold`,
      );
      assert.equal(
        secondSheet.getCell('C4').numFmt,
        '0.00',
        `${label}: second read appended format`,
      );
      cases++;
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS table column DXF output and round trip'
    : `Verified table column DXF imports, edits and second saves across ${cases} reader cases`,
);
