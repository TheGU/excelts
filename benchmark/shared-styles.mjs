// One large fill referenced by many cells should require one editable copy.
import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';
const count = 10000;
const stops = 512;
const input = new Workbook();
const cell = input.addWorksheet('Shared').getCell('A1');
cell.value = 1;
cell.fill = {
  type: 'gradient',
  gradient: 'angle',
  degree: 45,
  stops: Array.from({ length: stops }, (_, i) => ({
    position: i / (stops - 1),
    color: { argb: i % 2 ? 'FF112233' : 'FF445566' },
  })),
};
const variant = input.getWorksheet('Shared').getCell('B1');
variant.value = 2;
variant.fill = cell.fill;
variant.numFmt = '0.00';
const files = unzipSync(await input.xlsx.writeBuffer());
const part = 'xl/worksheets/sheet1.xml';
const original = strFromU8(files[part]);
assert.match(original, /<c r="A1" s="1"/);
assert.match(original, /<c r="B1" s="2"/);
const rows = Array.from(
  { length: count },
  (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${1 + (i % 2)}"><v>${i + 1}</v></c></row>`,
).join('');
files[part] = strToU8(
  original
    .replace(/<sheetData>.*<\/sheetData>/s, '<sheetData>' + rows + '</sheetData>')
    .replace(/<dimension ref="[^"]*"/, `<dimension ref="A1:A${count}"`),
);
const loaded = await new Workbook().xlsx.load(zipSync(files));
const sheet = loaded.getWorksheet('Shared');
const first = sheet.getCell('A1');
const second = sheet.getCell('A2');
assert.notEqual(first.style, second.style);
assert.equal(second.numFmt, '0.00');
assert.equal(first.fill, second.fill);
first.fill.stops[0].color.argb = 'FF778899';
for (let n = 1; n <= count; n++) {
  const current = sheet.getCell(n, 1);
  assert.equal(current.value, n);
  assert.equal(current.style, n % 2 ? first.style : second.style);
  assert.equal(current.fill.stops, first.fill.stops);
  assert.equal(current.fill.stops[0].color.argb, 'FF778899');
}
console.log(
  process.version,
  'verified',
  count,
  'cells across two formats sharing one',
  stops,
  'stop gradient',
);

// A shared merge can produce thousands of implicit followers. Duplicating
// its bottom row should not snapshot a 512-stop fill once per coordinate.
const wide = new Workbook().addWorksheet('Wide');
wide.getCell('A1').value = 'master';
wide.getCell('A1').fill = cell.fill;
wide.mergeCells('A1:XFD2');
wide.duplicateRow(2, 1, true);
// Read the count only. Looking up a follower allocates its handle.
const allocated = (row) => [...wide.findRow(row).allocatedCells()].length;
assert.equal(allocated(2), 0);
assert.equal(wide.getCell('XFD3').value, 'master');
assert.equal(wide.getCell('XFD3').style, wide.getCell('A1').style);
wide.getCell('XFD3').fill.stops[0].color.argb = 'FFABCDEF';
assert.equal(wide.getCell('A3').fill.stops[0].color.argb, 'FFABCDEF');
assert.equal(wide.getCell('A1').fill.stops[0].color.argb, 'FFABCDEF');
console.log(process.version, 'verified 16384 unmerged copies sharing the master fill');
wide.spliceRows(1, 0, ['added']);
assert.equal(wide.getCell('XFD4').style, wide.getCell('A2').style);
assert.equal(wide.getCell('XFD4').fill.stops[0].color.argb, 'FFABCDEF');
assert.equal(allocated(3), 0);
