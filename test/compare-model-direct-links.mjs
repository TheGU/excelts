// Compare direct cell merge links imported from fresh ExcelJS 4.4.0 models.
// Usage: node test/compare-model-direct-links.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');

function sourceBook() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Data');
  const master = sheet.getCell('C3');
  master.value = 'Title';
  master.font = { bold: true };
  sheet.getCell('B2').merge(master); // follower precedes master; shared style
  sheet.getCell('D3').merge(master, true); // independent style
  sheet.getCell('D3').font = { italic: true };
  sheet.getCell('E3').merge(master); // shared follower
  const blank = sheet.getCell('G5');
  sheet.getCell('F5').merge(blank);
  sheet.getCell('H5').merge(blank);
  sheet.mergeCells('A7:B7'); // ordinary rectangular merge beside direct links
  sheet.getCell('A7').value = 'Range';
  sheet.getCell('J8').value = 'Safe';
  sheet.getCell('K8').merge(sheet.getCell('J8'));
  return book;
}

const expected = [
  ['B2', 'C3', 'Title', false, true],
  ['D3', 'C3', 'Title', true, false],
  ['E3', 'C3', 'Title', false, true],
  ['F5', 'G5', null, false, false],
  ['H5', 'G5', null, false, false],
  ['K8', 'J8', 'Safe', false, false],
];

function check(sheet, label) {
  for (const [address, masterAddress, value, italic, bold] of expected) {
    const cell = sheet.getCell(address);
    assert.equal(cell.master.address, masterAddress, `${label}: ${address} master`);
    assert.equal(cell.value, value, `${label}: ${address} value`);
    assert.equal(Boolean(cell.font?.italic), italic, `${label}: ${address} italic`);
    assert.equal(Boolean(cell.font?.bold), bold, `${label}: ${address} bold`);
  }
  assert.equal(sheet.getCell('A7').master.address, 'A7', `${label}: normal merge master`);
  assert.equal(sheet.getCell('B7').master.address, 'A7', `${label}: normal merge follower`);
}

function xmlMergeRanges(bytes) {
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
  return [...xml.matchAll(/<mergeCell ref="([^"]+)"/g)].map(([, ref]) => ref);
}

const source = sourceBook();
const sourceSheet = source.getWorksheet('Data');
check(sourceSheet, 'ExcelJS source');
const sourceCells = new Map(
  sourceSheet.model.rows.flatMap((row) => row.cells.map((cell) => [cell.address, cell])),
);
for (const [address, master] of [
  ['B2', 'C3'],
  ['D3', 'C3'],
  ['E3', 'C3'],
  ['F5', 'G5'],
  ['H5', 'G5'],
  ['K8', 'J8'],
]) {
  const record = sourceCells.get(address);
  assert.equal(record.type, 1, `ExcelJS ${address} merge record`);
  assert.equal(record.master, master, `ExcelJS ${address} direct master`);
  assert.equal(record.directMerge, undefined, `ExcelJS ${address} has no ExcelTS marker`);
}

function edit(sheet, mode) {
  sheet.getCell('C3').value = 'Edited';
  for (const address of ['B2', 'D3', 'E3'])
    assert.equal(sheet.getCell(address).value, 'Edited', `${mode}: linked edit ${address}`);
  sheet.getCell('B2').font = { color: { argb: 'FFFF0000' } };
  assert.equal(sheet.getCell('C3').font.color.argb, 'FFFF0000', `${mode}: shared style edit`);
  sheet.getCell('D3').font = { underline: true };
  assert.equal(sheet.getCell('C3').font.underline, undefined, `${mode}: independent style edit`);
}

function checkExport(book) {
  const sheet = book.getWorksheet('Data');
  assert.equal(sheet.getCell('B7').master.address, 'A7');
  assert.equal(sheet.getCell('B7').value, 'Range');
  assert.equal(sheet.getCell('K8').master.address, 'J8');
  assert.equal(sheet.getCell('K8').value, 'Safe');
  assert.equal(sheet.getCell('C3').value, 'Edited');
  assert.equal(sheet.getCell('B2').isMerged, false);
}

edit(sourceBook().getWorksheet('Data'), 'ExcelJS reference');
let transfers = 0;
let reads = 0;
for (const mode of ['worksheet', 'workbook']) {
  const input = structuredClone(mode === 'worksheet' ? sourceSheet.model : source.model);
  const target = new ExcelTS.Workbook();
  if (mode === 'worksheet') target.addWorksheet('Data').model = input;
  else target.model = input;
  const sheet = target.getWorksheet('Data');
  check(sheet, `ExcelTS ${mode} transfer`);

  edit(sheet, mode);
  check(sourceSheet, 'original after target edit');

  const bytes = await target.xlsx.writeBuffer();
  // Sparse links stay out of XLSX because ExcelJS would merge unrelated cells.
  assert.deepEqual(xmlMergeRanges(bytes), ['A7:B7', 'J8:K8'], `${mode}: safe merge export`);
  for (const Reader of [ExcelJS, ExcelTS]) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    checkExport(loaded);
    const second = await loaded.xlsx.writeBuffer();
    for (const Other of [ExcelJS, ExcelTS]) {
      checkExport(await new Other.Workbook().xlsx.load(second));
      reads++;
    }
  }
  transfers++;
}
console.log(
  `Verified ${transfers} ExcelJS direct-link model transfers, live edits, safe XLSX export and ${reads} second reads`,
);
