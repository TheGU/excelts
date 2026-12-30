// Compare imported reversed and crossed merge and validation rectangles.
// Usage: node test/compare-import-corners.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

async function sourceBytes() {
  const book = new ExcelJS.Workbook();
  const merged = book.addWorksheet('Merged');
  merged.mergeCells('B3:D6');
  merged.getCell('B3').value = 'master value';
  const validated = book.addWorksheet('Validated');
  validated.dataValidations.add('B3:D6', {
    type: 'whole',
    operator: 'between',
    formulae: [1, 10],
  });
  return book.xlsx.writeBuffer();
}
function mutate(bytes, kind, range) {
  const files = unzipSync(bytes);
  const path = `xl/worksheets/sheet${kind === 'merge' ? 1 : 2}.xml`;
  const original = strFromU8(files[path]);
  const attribute = kind === 'merge' ? '<mergeCell ref' : 'sqref';
  const xml = original.replace(`${attribute}="B3:D6"`, `${attribute}="${range}"`);
  assert.notEqual(xml, original, 'fixture must contain the ordered reference');
  files[path] = strToU8(xml);
  return zipSync(files);
}
function check(book, context) {
  const merged = book.getWorksheet('Merged');
  const master = merged.getCell('B3');
  assert.equal(master.value, 'master value', `${context} master value`);
  for (const address of ['C4', 'D6']) {
    const cell = merged.getCell(address);
    assert.equal(cell.isMerged, true, `${context} ${address} merge membership`);
    assert.equal(cell.master, master, `${context} ${address} master`);
    assert.equal(cell.value, 'master value', `${context} ${address} follower value`);
  }
  assert.equal(merged.getCell('A1').isMerged, false, `${context} outside merge control`);
  const validated = book.getWorksheet('Validated');
  for (const address of ['B3', 'C4', 'D6']) {
    const rule = validated.getCell(address).dataValidation;
    assert.equal(rule.type, 'whole', `${context} ${address} validation type`);
    assert.equal(rule.operator, 'between', `${context} ${address} validation operator`);
    assert.deepEqual(rule.formulae, [1, 10], `${context} ${address} validation bounds`);
  }
  assert.equal(
    validated.getCell('A1').dataValidation,
    undefined,
    `${context} outside validation control`,
  );
}

let reads = 0;
let secondSaves = 0;
const ordered = await sourceBytes();
for (const [kind, range] of [
  ['merge', 'D6:B3'],
  ['merge', 'B6:D3'],
  ['validation', 'D6:B3'],
  ['validation', 'B6:D3'],
]) {
  const bytes = mutate(ordered, kind, range);
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    check(loaded, `${kind} ${range} -> ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`);
    reads++;
    const saved = await loaded.xlsx.writeBuffer();
    const parts = unzipSync(saved);
    assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']), /<mergeCell ref="B3:D6"/);
    assert.match(strFromU8(parts['xl/worksheets/sheet2.xml']), /sqref="B3:D6"/);
    for (const Next of libraries) {
      const finalBook = await new Next.Workbook().xlsx.load(saved);
      check(finalBook, `${kind} ${range} second save`);
      secondSaves++;
    }
  }
}
console.log(
  `Verified imported merge and validation corners: ${reads} reads, ${secondSaves} second saves.`,
);
