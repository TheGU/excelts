#!/usr/bin/env node
// Paired probes for the synchronous XLSX record reconciliation boundary.
// Usage: node test/compare-reconcile.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(`${refPath}/package.json`);
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const writer = new ExcelJS.Workbook();
writer.properties.date1904 = false;
const first = writer.addWorksheet('Primary');
const second = writer.addWorksheet('Secondary');
first.getCell('A1').value = 'shared';
first.getCell('B1').value = new Date(Date.UTC(2024, 0, 2));
first.getCell('B1').numFmt = 'yyyy-mm-dd';
first.getCell('C1').value = { formula: '1+1', result: 2, shareType: 'shared', ref: 'C1:C2' };
first.getCell('C2').value = { sharedFormula: 'C1', result: 3 };
first.getCell('D1').value = { text: 'jump', hyperlink: 'https://example.test/' };
first.getCell('E1').value = { text: 'internal', hyperlink: "#'Secondary'!A1" };
first.getCell('F1').value = 'noted';
first.getCell('F1').note = 'comparison note';
first.getCell('G1').value = 'table';
first.addTable({
  name: 'ProbeTable',
  ref: 'G1',
  headerRow: false,
  columns: [{ name: 'Value' }],
  rows: [['table']],
});
second.getCell('A1').value = 'shared';
second.getCell('A2').value = 'target';
first.pageSetup.printArea = 'A1:G3';
writer.definedNames.add('Primary!$A$1', 'ProbeName');
const png = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jgS8AAAAASUVORK5CYII=',
  'base64',
);
const imageId = writer.addImage({ buffer: png, extension: 'png' });
first.addImage(imageId, { tl: { col: 7, row: 0 }, br: { col: 8, row: 1 } });

const bytes = await writer.xlsx.writeBuffer({ useSharedStrings: true, useStyles: true });

function project(model) {
  return {
    sheets: model.worksheets.map((sheet) => ({
      id: sheet.id,
      sheetNo: sheet.sheetNo,
      name: sheet.name,
      state: sheet.state,
    })),
    sharedStrings: model.sharedStrings,
    styles: model.styles,
    properties: model.properties,
    definedNames: model.definedNames,
    cells: model.worksheets.map((sheet) =>
      sheet.rows
        .flatMap((row) =>
          (row.cells || []).map((cell) => ({
            address: cell.address,
            value: cell.value,
            type: cell.type,
            styleId: cell.styleId,
            formula: cell.formula,
            result: cell.result,
            sharedFormula: cell.sharedFormula,
            hyperlink: cell.hyperlink,
            text: cell.text,
            note: cell.comment?.note.texts.map((run) => run.text),
            numFmt: cell.style?.numFmt,
          })),
        )
        .filter((cell) => cell.address),
    ),
    printAreas: model.worksheets.map((sheet) => sheet.pageSetup && sheet.pageSetup.printArea),
    relationships: model.worksheetRels,
    comments: model.comments,
    tables: model.worksheets.flatMap((sheet) => sheet.tables.map((table) => table.name)),
    pictures: model.worksheets.flatMap((sheet) => (sheet.media || []).map((image) => image.range)),
  };
}

async function readWith(reconcile) {
  const workbook = new ExcelJS.Workbook();
  const xlsx = workbook.xlsx;
  let observed;
  xlsx.reconcile = (model, options) => {
    reconcile(model, options);
    // Capture the reconciled records at the call boundary, before xlsx.load publishes model.
    observed = project(model);
  };
  await xlsx.load(Buffer.from(bytes));
  assert.ok(observed, 'xlsx.reconcile was called during load');
  return observed;
}

const reference = await readWith((model, options) => {
  const xlsx = new ExcelJS.Workbook().xlsx;
  xlsx.reconcile(model, options);
});
assert.equal(reference.pictures.length, 1);
assert.deepEqual(reference.tables, ['ProbeTable']);
assert.deepEqual(reference.cells[0].find((c) => c.address === 'F1').note, ['comparison note']);
assert.equal(reference.cells[0].find((c) => c.address === 'C2').sharedFormula, 'C1');
if (referenceOnly) console.log(JSON.stringify(reference, null, 2));
else {
  const ExcelTS = await import('@thegu/excelts');
  const actual = await readWith((model, options) =>
    new ExcelTS.Workbook().xlsx.reconcile(model, options),
  );
  assert.deepEqual(actual, reference);
  console.log('ExcelTS XLSX reconciliation matches ExcelJS 4.4.0');
}
