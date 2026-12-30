#!/usr/bin/env node
// Compare copies of the bottom row of a multi-row shared formula group.
// Usage: node test/compare-duplicate-shared-tail.mjs /tmp/excelts-reference [--reference]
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

function create(Library, insert, manual) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Report');
  sheet.getRow(4).height = 27;
  if (manual) {
    sheet.getCell('C3').value = { formula: 'A1+1', result: 2 };
    sheet.getCell('E4').value = { sharedFormula: 'C3', result: 7 };
  } else {
    sheet.fillFormula('C3:E4', 'A1+1', (row, col) => (row - 3) * 3 + col - 1, 'shared');
  }
  sheet.getCell('A5').value = 'marker';
  sheet.duplicateRow(4, 2, insert);
  return { workbook, sheet };
}

function check(sheet, insert, manual, label, expectedRef) {
  assert.equal(sheet.getCell('A5').value, null, `${label}: original marker moved`);
  assert.equal(sheet.getCell('A7').value, insert ? 'marker' : null, `${label}: marker destination`);
  for (const row of [4, 5, 6]) assert.equal(sheet.getRow(row).height, 27, label);
  const master = sheet.getCell('C3').value;
  assert.equal(master.formula, 'A1+1', `${label}: master expression`);
  assert.equal(master.result, 2, `${label}: master cache`);
  assert.equal(master.shareType, expectedRef ? 'shared' : undefined, `${label}: master type`);
  assert.equal(master.ref, expectedRef, `${label}: master bounds`);

  for (let row = 3; row <= 6; row++) {
    for (let col = 3; col <= 5; col++) {
      const cell = sheet.getCell(row, col);
      const address = cell.address;
      const result = (Math.min(row, 4) - 3) * 3 + col - 1;
      const isMaster = row === 3 && col === 3;
      if (isMaster) continue;
      if (manual && (col !== 5 || row === 3)) {
        assert.equal(cell.value, null, `${label}: ${address} remains empty`);
        continue;
      }
      assert.equal(cell.value.sharedFormula, 'C3', `${label}: ${address} links to C3`);
      const translated = `${String.fromCharCode(64 + col - 2)}${row - 2}+1`;
      assert.equal(cell.formula, translated, `${label}: ${address} translated formula`);
      assert.equal(cell.result, result, `${label}: ${address} cache`);
    }
  }
}

function checkXml(bytes, label, expectedRef, manual) {
  const files = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const cells = new Map(
    [...xml.matchAll(/<c r="([A-Z]+[0-9]+)">(.*?)<\/c>/gs)].map(([, address, body]) => [
      address,
      body,
    ]),
  );
  const master = cells.get('C3');
  const match = master?.match(
    /<f t="shared" ref="([A-Z0-9:]+)" si="([0-9]+)">(.*?)<\/f><v>(.*?)<\/v>/,
  );
  assert.ok(match, `${label}: master XML exists`);
  assert.equal(match[1], expectedRef, `${label}: master XML bounds`);
  assert.equal(match[3], 'A1+1', `${label}: master XML expression`);
  assert.equal(match[4], '2', `${label}: master XML cache`);
  for (let row = 3; row <= 6; row++) {
    for (let col = 3; col <= 5; col++) {
      if (row === 3 && col === 3) continue;
      if (manual && (col !== 5 || row === 3)) continue;
      const address = `${String.fromCharCode(64 + col)}${row}`;
      const body = cells.get(address);
      assert.ok(
        body?.startsWith(`<f t="shared" si="${match[2]}"/>`),
        `${label}: ${address} XML link`,
      );
      assert.ok(
        body.endsWith(`<v>${(Math.min(row, 4) - 3) * 3 + col - 1}</v>`),
        `${label}: ${address} XML cache`,
      );
    }
  }
}

let transfers = 0;
for (const manual of [false, true]) {
  for (const insert of [true, false]) {
    for (const [writerName, Writer] of [
      ['ExcelJS', ExcelJS],
      ...(ExcelTS ? [['ExcelTS', ExcelTS]] : []),
    ]) {
      const { workbook, sheet } = create(Writer, insert, manual);
      const label = `${manual ? 'manual' : 'declared'} ${insert ? 'insert' : 'overwrite'} ${writerName}`;
      const referenceBehavior = writerName === 'ExcelJS';
      const inMemoryRef = manual ? undefined : referenceBehavior ? 'C3:E4' : 'C3:E6';
      check(sheet, insert, manual, `${label} before save`, inMemoryRef);
      const bytes = await workbook.xlsx.writeBuffer();
      const xmlRef = referenceBehavior && !manual ? 'C3:E4' : 'C3:E6';
      checkXml(bytes, label, xmlRef, manual);
      if (referenceBehavior && !manual) {
        // The upstream writer leaves its copied followers outside the declared group.
        const original = await new ExcelJS.Workbook().xlsx.load(bytes);
        check(original.getWorksheet('Report'), insert, manual, label, 'C3:E4');
        // ExcelTS writes them with their own expressions, which any reader can resolve.
        if (ExcelTS) {
          const copy = await new ExcelTS.Workbook().xlsx.load(bytes);
          const saved = await new ExcelJS.Workbook().xlsx.load(await copy.xlsx.writeBuffer());
          original.getWorksheet('Report').eachRow((row) =>
            row.eachCell(({ address, formula, result }) => {
              for (const book of [copy, saved]) {
                const found = book.getWorksheet('Report').getCell(address);
                assert.equal(found.formula, formula, `${label} ${address}`);
                assert.equal(found.result, result, `${label} ${address}`);
              }
            }),
          );
        }
        continue;
      }
      for (const Reader of readers) {
        const readerName = Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS';
        const restored = await new Reader.Workbook().xlsx.load(bytes);
        check(
          restored.getWorksheet('Report'),
          insert,
          manual,
          `${label} read by ${readerName}`,
          'C3:E6',
        );
        const secondBytes = await restored.xlsx.writeBuffer();
        checkXml(secondBytes, `${label} second save`, 'C3:E6', manual);
        const second = await new (ExcelTS ?? ExcelJS).Workbook().xlsx.load(secondBytes);
        check(second.getWorksheet('Report'), insert, manual, `${label} second read`, 'C3:E6');
        transfers++;
      }
    }
  }
}

console.log(
  referenceOnly
    ? 'Verified ExcelJS duplicateRow shared tail references'
    : `Verified shared formula tail copies across ${transfers} XLSX transfers and second saves`,
);
