#!/usr/bin/env node
// Compare worksheet splices that remove complete shared or array formula groups.
// Usage: node test/compare-splice-removed-formulas.mjs /tmp/excelts-reference [--reference]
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
const readers = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

const cases = [
  {
    name: 'delete rows',
    bounds: 'C3:D4',
    cells: ['C3', 'D3', 'C4', 'D4'],
    marker: 'E3',
    edit: (s) => s.spliceRows(3, 2),
  },
  {
    name: 'delete columns',
    bounds: 'C3:D4',
    cells: ['C3', 'D3', 'C4', 'D4'],
    marker: 'C5',
    edit: (s) => s.spliceColumns(3, 2),
  },
  {
    name: 'replace rows',
    bounds: 'C3:D4',
    cells: ['C3', 'D3', 'C4', 'D4'],
    marker: 'E5',
    edit: (s) => s.spliceRows(3, 2, ['replacement 1'], ['replacement 2']),
  },
  {
    name: 'replace columns',
    bounds: 'C3:D4',
    cells: ['C3', 'D3', 'C4', 'D4'],
    marker: 'E5',
    edit: (s) => s.spliceColumns(3, 2, ['replacement 1'], ['replacement 2']),
  },
  {
    name: 'delete one-row group horizontally',
    bounds: 'C3:D3',
    cells: ['C3', 'D3'],
    source: 'E3',
    marker: 'C3',
    edit: (s) => s.getRow(3).splice(3, 2),
  },
];
function create(Library, c, mode) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Formulas');
  sheet.fillFormula(c.bounds, 'A1+1', [2, 3, 4, 5].slice(0, c.cells.length), mode);
  sheet.getCell(c.source ?? 'E5').value = 55;
  c.edit(sheet);
  return { workbook, sheet };
}

function verifyRemoved(sheet, c, stale, label) {
  for (const address of c.cells) {
    if (address === c.marker) continue;
    const value = sheet.findCell(address)?.value ?? null;
    const expected = stale && address === 'C4' ? 4 : stale && address === 'D4' ? 5 : null;
    assert.equal(value, expected, `${label} at ${address}`);
  }
  assert.equal(sheet.getCell(c.marker).value, 55, `${label} marker`);
}

function inspectXml(bytes, label) {
  const files = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  // Worksheet dimensions can still have the old rectangle as their ref.
  // The fixture has no formulas outside the group being removed.
  assert.doesNotMatch(xml, /<f\b/, label);
}

let transfers = 0;
for (const c of cases)
  for (const mode of ['shared', 'array']) {
    for (const [writerName, Writer] of readers) {
      const { workbook, sheet } = create(Writer, c, mode);
      const label = `${c.name} ${mode} ${writerName}`;
      const upstreamRowDeletion = writerName === 'ExcelJS' && c.name === 'delete rows';
      if (upstreamRowDeletion && mode === 'shared') {
        await assert.rejects(workbook.xlsx.writeBuffer(), /shared formula master.*C4/i, label);
        continue;
      }
      // ExcelJS retains two detached array results after deleting the whole group.
      const stale = upstreamRowDeletion && mode === 'array';
      verifyRemoved(sheet, c, stale, label);
      const bytes = await workbook.xlsx.writeBuffer();
      inspectXml(bytes, label);
      for (const [readerName, Reader] of readers) {
        const pair = label + ' to ' + readerName;
        const restored = await new Reader.Workbook().xlsx.load(bytes);
        verifyRemoved(restored.getWorksheet('Formulas'), c, stale, pair);
        const second = await restored.xlsx.writeBuffer();
        inspectXml(second, pair + ' second save');
        const again = await new Writer.Workbook().xlsx.load(second);
        verifyRemoved(again.getWorksheet('Formulas'), c, stale, pair + ' second read');
        transfers++;
      }
    }
  }
assert.equal(transfers, referenceOnly ? 9 : 38);
console.log(
  `Verified ${cases.length} edits for both group types across ${transfers} XLSX transfers and second saves`,
);
