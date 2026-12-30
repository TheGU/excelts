#!/usr/bin/env node
// Compare shared and array formula groups through worksheet row and column splices.
// Usage: node test/compare-splice-formulas.mjs /tmp/excelts-reference [--reference]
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

const cases = [
  {
    name: 'insert row 1',
    bounds: 'C4:D5',
    cells: ['C4', 'D4', 'C5', 'D5'],
    edit: (s) => s.insertRow(1, ['Title']),
  },
  {
    name: 'delete row 1',
    bounds: 'C2:D3',
    cells: ['C2', 'D2', 'C3', 'D3'],
    edit: (s) => s.spliceRows(1, 1),
  },
  {
    name: 'insert column 1',
    bounds: 'D3:E4',
    cells: ['D3', 'E3', 'D4', 'E4'],
    edit: (s) => s.spliceColumns(1, 0, ['Title']),
  },
  {
    name: 'delete column 1',
    bounds: 'B3:C4',
    cells: ['B3', 'C3', 'B4', 'C4'],
    edit: (s) => s.spliceColumns(1, 1),
  },
];
const results = [1, 2, 3, 4];
const formulas = ['A1+$B$2', 'B1+$B$2', 'A2+$B$2', 'B2+$B$2'];

function create(Library, mode, c) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Report');
  sheet.fillFormula('C3:D4', 'A1+$B$2', (row, col) => (row - 3) * 2 + col - 2, mode);
  c.edit(sheet);
  return { workbook, sheet };
}

function check(sheet, c, mode, label, { stale = false } = {}) {
  const master = sheet.getCell(c.cells[0]).value;
  assert.equal(master.formula, 'A1+$B$2', `${label}: master formula`);
  assert.equal(master.result, 1, `${label}: master cache`);
  assert.equal(master.shareType, mode, `${label}: master type`);
  assert.equal(master.ref, stale ? 'C3:D4' : c.bounds, `${label}: group bounds`);
  for (let i = 0; i < c.cells.length; i++) {
    const cell = sheet.getCell(c.cells[i]);
    if (!stale && mode === 'shared')
      assert.equal(cell.result, results[i], `${label}: ${cell.address} cache`);
    if (i === 0) continue;
    if (mode === 'shared') {
      if (!stale)
        assert.equal(cell.formula, formulas[i], `${label}: ${cell.address} translated formula`);
      assert.equal(
        cell.value.sharedFormula,
        stale ? 'C3' : c.cells[0],
        `${label}: ${cell.address} master link`,
      );
    } else assert.equal(cell.value, results[i], `${label}: ${cell.address} array cache`);
  }
}

function checkXml(bytes, c, mode, label) {
  const files = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const cells = new Map(
    [...xml.matchAll(/<c r="([A-Z]+[0-9]+)">(.*?)<\/c>/gs)].map(([, address, body]) => [
      address,
      body,
    ]),
  );
  const id = mode === 'shared' ? ' si="0"' : '';
  assert.equal(
    cells.get(c.cells[0]),
    '<f t="' + mode + '" ref="' + c.bounds + '"' + id + '>A1+$B$2</f><v>1</v>',
    label + ' master XML',
  );
  for (let i = 1; i < c.cells.length; i++) {
    const link = mode === 'shared' ? '<f t="shared" si="0"/>' : '';
    assert.equal(
      cells.get(c.cells[i]),
      link + '<v>' + results[i] + '</v>',
      label + ' XML for ' + c.cells[i],
    );
  }
}

let transfers = 0;
for (const c of cases)
  for (const mode of ['shared', 'array']) {
    for (const [writerName, Writer] of [
      ['ExcelJS', ExcelJS],
      ...(ExcelTS ? [['ExcelTS', ExcelTS]] : []),
    ]) {
      const { workbook, sheet } = create(Writer, mode, c);
      check(sheet, c, mode, `${c.name} ${mode} ${writerName} before save`, {
        stale: writerName === 'ExcelJS',
      });
      if (writerName === 'ExcelJS' && mode === 'shared') {
        await assert.rejects(
          workbook.xlsx.writeBuffer(),
          /shared formula/i,
          `${c.name}: ExcelJS shared save remains broken`,
        );
        continue;
      }
      const bytes = await workbook.xlsx.writeBuffer();
      if (writerName === 'ExcelJS' && mode === 'array') {
        const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
        assert.ok(xml.includes('ref="C3:D4"'), `${c.name}: ExcelJS retains stale array bounds`);
        continue;
      }
      checkXml(bytes, c, mode, `${c.name} ${mode} ${writerName}`);
      for (const Reader of readers) {
        const restored = await new Reader.Workbook().xlsx.load(bytes);
        check(
          restored.getWorksheet('Report'),
          c,
          mode,
          `${c.name} ${mode} ${writerName} to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`,
        );
        const second = await new ExcelTS.Workbook().xlsx.load(await restored.xlsx.writeBuffer());
        check(second.getWorksheet('Report'), c, mode, c.name + ' ' + mode + ' second read');
        transfers++;
      }
    }
  }
console.log(
  referenceOnly
    ? 'Verified stale ExcelJS references after eight formula splices'
    : `Verified eight formula splice cases across ${transfers} XLSX transfers and second reads`,
);
