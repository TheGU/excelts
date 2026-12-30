#!/usr/bin/env node
// Compare complete horizontal formula groups copied by duplicateRow.
// Usage: node test/compare-duplicate-formulas.mjs /tmp/excelts-reference [--reference]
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
const readers = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function create(Library, mode, insert) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Report');
  sheet.getRow(3).height = 27;
  sheet.fillFormula('C3:E3', 'A1+1', (_row, col) => col - 1, mode);
  sheet.getCell('A4').value = 'marker';
  sheet.duplicateRow(3, 2, insert);
  return { workbook, sheet };
}

function check(sheet, mode, insert, label, upstream = false) {
  assert.equal(sheet.getCell('A4').value, null, label);
  assert.equal(sheet.getCell('A6').value, insert ? 'marker' : null, label);
  for (const row of [3, 4, 5]) {
    const group = upstream ? 3 : row;
    const master = sheet.getCell(`C${row}`).value;
    assert.equal(master.formula, 'A1+1', `${label}: C${row} literal expression`);
    assert.equal(master.result, 2, `${label}: C${row} cached result`);
    assert.equal(master.shareType, mode, `${label}: C${row} group type`);
    assert.equal(master.ref, `C${group}:E${group}`, `${label}: C${row} group bounds`);
    assert.equal(sheet.getRow(row).height, 27, `${label}: copied row height`);
    for (let col = 4; col <= 5; col++) {
      const cell = sheet.getCell(row, col);
      if (mode === 'shared') {
        assert.equal(
          cell.value.sharedFormula,
          `C${group}`,
          `${label}: ${cell.address} master link`,
        );
        const column = col === 4 ? 'B' : 'C';
        assert.equal(cell.formula, `${column}${row - group + 1}+1`, label);
        assert.equal(cell.result, col - 1, `${label}: ${cell.address} cache`);
      } else assert.equal(cell.value, col - 1, `${label}: ${cell.address} array cache`);
    }
  }
}

function checkXml(bytes, mode, label, upstream = false) {
  const files = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const cells = new Map(
    [...xml.matchAll(/<c r="([A-Z]+[0-9]+)">(.*?)<\/c>/gs)].map(([, a, b]) => [a, b]),
  );
  const ids = new Set();
  for (const row of [3, 4, 5]) {
    const group = upstream ? 3 : row;
    const body = cells.get(`C${row}`);
    const match = body?.match(
      /<f t="(shared|array)" ref="([A-Z0-9:]+)"(?: si="([0-9]+)")?>(.*?)<\/f><v>(.*?)<\/v>/,
    );
    assert.ok(match, `${label}: C${row} master XML exists`);
    assert.equal(match[1], mode, `${label}: C${row} XML group type`);
    assert.equal(match[2], `C${group}:E${group}`, `${label}: C${row} XML bounds`);
    assert.equal(match[4], 'A1+1', `${label}: C${row} literal XML expression`);
    assert.equal(match[5], '2', `${label}: C${row} XML cache`);
    if (mode === 'shared') {
      assert.ok(match[3] !== undefined, `${label}: C${row} shared id`);
      assert.ok(!ids.has(match[3]), `${label}: independent shared id`);
      ids.add(match[3]);
    }
    for (let col = 4; col <= 5; col++) {
      const address = `${String.fromCharCode(64 + col)}${row}`;
      const follower = cells.get(address);
      assert.ok(follower, `${label}: ${address} XML exists`);
      if (mode === 'shared')
        assert.ok(
          follower.startsWith(`<f t="shared" si="${upstream ? '0' : match[3]}"/>`),
          `${label}: ${address} shared XML link`,
        );
      else assert.ok(follower.startsWith('<v>'), `${label}: ${address} array follower XML`);
      assert.ok(follower.endsWith(`<v>${col - 1}</v>`), `${label}: ${address} XML cache`);
    }
  }
}

let transfers = 0;
for (const mode of ['shared', 'array']) {
  for (const insert of [true, false]) {
    for (const [writerName, Writer] of [
      ['ExcelJS', ExcelJS],
      ...(ExcelTS ? [['ExcelTS', ExcelTS]] : []),
    ]) {
      const { workbook, sheet } = create(Writer, mode, insert);
      const label = `${mode} ${insert ? 'insert' : 'overwrite'} ${writerName}`;
      // ExcelJS writes distinct master IDs but all followers still use the first ID.
      // Both kinds of copied master retain the source bounds.
      const upstream = writerName === 'ExcelJS';
      check(sheet, mode, insert, `${label} before save`, upstream);
      const bytes = await workbook.xlsx.writeBuffer();
      checkXml(bytes, mode, label, upstream);
      if (upstream) continue;
      for (const Reader of readers) {
        const restored = await new Reader.Workbook().xlsx.load(bytes);
        check(
          restored.getWorksheet('Report'),
          mode,
          insert,
          `${label} to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`,
        );
        const saved = await restored.xlsx.writeBuffer();
        checkXml(saved, mode, `${label} second save`);
        const second = await new ExcelTS.Workbook().xlsx.load(saved);
        check(second.getWorksheet('Report'), mode, insert, `${label} second save`);
        transfers++;
      }
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS duplicateRow group references'
    : `Verified duplicateRow formula groups across ${transfers} XLSX transfers and second saves`,
);
