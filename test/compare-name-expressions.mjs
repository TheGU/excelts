#!/usr/bin/env node
// Compare formula-valued workbook defined names across ExcelJS and ExcelTS.
// Usage: node test/compare-name-expressions.mjs /tmp/excelts-reference [--reference]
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
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const workbookPath = 'xl/workbook.xml';

const expressions = [
  ['SimpleExpr', '1+2'],
  ['Revenue', 'Report!$A$1*3'],
  ['RangeExpr', 'SUM(Report!$A$1:$A$3)'],
  ['CommaExpr', 'IF(Report!$A$1=2,"a,b","c")'],
  ['OffsetExpr', 'OFFSET(Report!$A$1,0,0,3,1)'],
];

async function fixture() {
  const book = new ExcelJS.Workbook();
  const report = book.addWorksheet('Report');
  report.getCell('A1').value = 2;
  report.getCell('B1').value = { formula: 'Revenue', result: 6 };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[workbookPath]);
  const names =
    '<definedNames>' +
    expressions
      .map(([name, formula]) => `<definedName name="${name}">${formula}</definedName>`)
      .join('') +
    '</definedNames>';
  files[workbookPath] = strToU8(xml.replace('</sheets>', `</sheets>${names}`));
  return Buffer.from(zipSync(files));
}

function decode(text) {
  return text
    .replaceAll('&quot;', '"')
    .replaceAll('&apos;', "'")
    .replaceAll('&lt;', '<')
    .replaceAll('&gt;', '>')
    .replaceAll('&amp;', '&');
}
function nameEntries(bytes) {
  const xml = strFromU8(unzipSync(bytes)[workbookPath]);
  return [...xml.matchAll(/<definedName\b([^>]*)>(.*?)<\/definedName>/gs)].map((m) => {
    const name = /\bname="([^"]+)"/.exec(m[1])?.[1];
    return { name, formula: decode(m[2]) };
  });
}
function checkFormulaCell(book) {
  const cell = book.getWorksheet('Report')?.getCell('B1').value;
  assert.equal(typeof cell, 'object');
  assert.equal(cell.formula, 'Revenue');
  assert.equal(cell.result, 6);
}
function checkExcelTSModel(book) {
  checkFormulaCell(book);
  assert.deepEqual(
    book.model.definedNameFormulas,
    expressions.map(([name, formula]) => ({ name, formula })),
  );
}
function checkExcelJSSaved(entries) {
  // ExcelJS 4.4.0 loses the arithmetic and comma-separated expressions, and
  // mistakes the first function token for a worksheet name.
  assert.deepEqual(entries, [
    { name: 'Revenue', formula: 'Report!$A$1' },
    { name: 'RangeExpr', formula: "'SUM(Report'!$A$1:$A$3" },
    { name: 'CommaExpr', formula: "'IF(Report'!$A$1" },
    { name: 'OffsetExpr', formula: "'OFFSET(Report'!$A$1" },
  ]);
}

const bytes = await fixture();
assert.deepEqual(
  nameEntries(bytes),
  expressions.map(([name, formula]) => ({ name, formula })),
);
let reads = 0;
for (const Reader of libraries) {
  const isExcelTS = Reader === ExcelTS;
  const book = await new Reader.Workbook().xlsx.load(bytes);
  if (isExcelTS) checkExcelTSModel(book);
  else checkFormulaCell(book);
  reads++;
  const saved = await book.xlsx.writeBuffer();
  const entries = nameEntries(saved);
  if (isExcelTS)
    assert.deepEqual(
      entries,
      expressions.map(([name, formula]) => ({ name, formula })),
    );
  else checkExcelJSSaved(entries);
  for (const Next of libraries) {
    if (Next === ExcelTS && !isExcelTS) {
      // ExcelJS wrote references to nonexistent tabs such as 'SUM(Report'.
      const partial = await new Next.Workbook().xlsx.load(saved);
      checkFormulaCell(partial);
      assert.deepEqual(partial.definedNames.model, [{ name: 'Revenue', ranges: ['Report!$A$1'] }]);
      assert.equal(partial.model.definedNameFormulas, undefined);
      reads++;
      continue;
    }
    const second = await new Next.Workbook().xlsx.load(saved);
    if (Next === ExcelTS && isExcelTS) checkExcelTSModel(second);
    else checkFormulaCell(second);
    const secondSave = await second.xlsx.writeBuffer();
    const secondEntries = nameEntries(secondSave);
    if (Next === ExcelTS)
      assert.deepEqual(
        secondEntries,
        expressions.map(([name, formula]) => ({ name, formula })),
      );
    else checkExcelJSSaved(secondEntries);
    reads++;
  }
}
console.log(`Checked formula-valued defined names in ${reads} document reads and second saves`);
