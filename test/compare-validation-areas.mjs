#!/usr/bin/env node
// Compare edits to a validation shared by disjoint areas in an XLSX file.
// Usage: node test/compare-validation-areas.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const imported = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = imported
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', imported.default],
    ]
  : [['ExcelJS', ExcelJS]];

async function fixture() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Areas');
  const rule = {
    type: 'whole',
    operator: 'between',
    formulae: [1, 10],
    prompt: 'Original',
    showInputMessage: true,
  };
  sheet.getCell('A1').dataValidation = rule;
  sheet.getCell('H1').dataValidation = { ...rule, formulae: [...rule.formulae] };
  const files = unzipSync(new Uint8Array(await book.xlsx.writeBuffer()));
  let xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const records = [...xml.matchAll(/<dataValidation\b[^>]*>[\s\S]*?<\/dataValidation>/g)];
  assert.equal(records.length, 2, 'fixture starts with two independent rules');
  xml = xml.replace(records[0][0], records[0][0].replace('sqref="A1"', 'sqref="A1:A3 C2:D4 F1"'));
  files['xl/worksheets/sheet1.xml'] = strToU8(xml);
  return zipSync(files);
}

function values(sheet, addresses, expected, label) {
  for (const address of addresses) {
    const rule = sheet.getCell(address).dataValidation;
    assert.deepEqual(rule.formulae, [1, expected], `${label}: ${address} formulae`);
    assert.equal(
      rule.prompt,
      expected >= 20 ? 'Changed' : 'Original',
      `${label}: ${address} prompt`,
    );
  }
}

let checks = 0;
const bytes = await fixture();
for (const [readerName, Reader] of libraries) {
  const label = `ExcelJS fixture -> ${readerName}`;
  const loaded = await new Reader.Workbook().xlsx.load(bytes);
  const sheet = loaded.getWorksheet('Areas');
  values(sheet, ['A1', 'A2', 'A3', 'C2', 'D4', 'F1', 'H1'], 10, label);
  sheet.getCell('A1').dataValidation.formulae[1] = 20;
  sheet.getCell('A1').dataValidation.prompt = 'Changed';
  values(sheet, ['A1', 'A2', 'A3', 'C2', 'D4', 'F1'], 20, label);
  values(sheet, ['H1'], 10, `${label} independent record`);

  const saved = await loaded.xlsx.writeBuffer();
  for (const [secondName, SecondReader] of libraries) {
    const reloaded = await new SecondReader.Workbook().xlsx.load(saved);
    const again = reloaded.getWorksheet('Areas');
    values(again, ['A1', 'A2', 'A3', 'C2', 'D4', 'F1'], 20, `${label} -> ${secondName}`);
    values(again, ['H1'], 10, `${label} -> ${secondName} independent record`);
    again.getCell('C2').dataValidation.formulae[1] = 30;
    values(again, ['C2'], 30, `${label} -> ${secondName} local edit`);
    values(again, ['A1', 'A2', 'A3', 'F1'], 20, `${label} -> ${secondName} other areas`);
    values(again, ['D4'], 30, `${label} -> ${secondName} same area`);
    values(again, ['H1'], 10, `${label} -> ${secondName} other record`);
    const secondSave = await reloaded.xlsx.writeBuffer();
    const final = await new SecondReader.Workbook().xlsx.load(secondSave);
    values(final.getWorksheet('Areas'), ['C2', 'D4'], 30, `${label} -> ${secondName} second save`);
    values(
      final.getWorksheet('Areas'),
      ['A1', 'A2', 'A3', 'F1'],
      20,
      `${label} -> ${secondName} second save`,
    );
    values(final.getWorksheet('Areas'), ['H1'], 10, `${label} -> ${secondName} second save`);
    checks++;
  }
}
console.log(
  `Verified shared validation areas and independent records, including ${checks} second-save checks.`,
);
