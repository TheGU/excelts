#!/usr/bin/env node
// Compare imported number-format IDs through structured workbook model transfers.
// Usage: node test/compare-model-formats.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import {
  accountingBytes,
  accountingIds,
  exportedNumberFormats,
  isLocaleDate,
  localeBytes,
  localeIds,
  serialDate,
} from './accounting-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, await import('@thegu/excelts')];

function expectedCells(kind, ids) {
  const out = new Map();
  ids.forEach((id, i) => {
    out.set(`A${i + 1}`, id);
    if (kind === 'locale') out.set(`B${i + 1}`, id);
  });
  return out;
}

// ExcelTS reads the East Asian dates as dates, ExcelJS as numbers.
function checkCells(workbook, kind, ids) {
  const sheet = workbook.getWorksheet(kind === 'accounting' ? 'Accounting' : 'Locale');
  assert.ok(sheet);
  ids.forEach((id, i) => {
    const row = sheet.getRow(i + 1);
    const a = row.getCell(1);
    if (kind === 'accounting') {
      assert.equal(a.value, -1234.56, a.address);
      assert.equal(row.getCell(2).value, -1234.56, row.getCell(2).address);
    } else {
      const dates = !(workbook instanceof ExcelJS.Workbook) && isLocaleDate(id);
      const [value, result] = [45292.5, 0.5].map((serial) => (dates ? serialDate(serial) : serial));
      assert.deepEqual(a.value, value, a.address);
      assert.deepEqual(
        row.getCell(2).value?.result ?? row.getCell(2).value,
        result,
        row.getCell(2).address,
      );
      assert.equal(
        row.getCell(2).value?.formula ?? row.getCell(2).formula,
        `A${i + 1}`,
        row.getCell(2).address,
      );
      assert.equal(row.getCell(3).value, 45292.5, row.getCell(3).address);
    }
  });
}

let modelTransfers = 0;
let xmlCellsChecked = 0;
let readerWriterPairs = 0;
for (const [kind, ids] of [
  ['accounting', accountingIds],
  ['locale', localeIds],
]) {
  const fixture = kind === 'accounting' ? accountingBytes : localeBytes;
  for (const Source of libraries) {
    const bytes = await fixture(Source);
    for (const Reader of libraries) {
      const imported = await new Reader.Workbook().xlsx.load(bytes);
      checkCells(imported, kind, ids);
      const clone = new Reader.Workbook();
      clone.model = structuredClone(imported.model);
      checkCells(clone, kind, ids);
      const saved = await clone.xlsx.writeBuffer();
      const actual = exportedNumberFormats(saved).cells;
      const expected = expectedCells(kind, ids);
      for (const [address, id] of expected) {
        const observed = actual.get(address);
        assert.equal(observed, Reader === ExcelJS ? 0 : id, `${kind} ${address}`);
        xmlCellsChecked++;
      }
      // Reload the transferred output with each available reader, checking cached values too.
      for (const Next of libraries) {
        const reloaded = await new Next.Workbook().xlsx.load(saved);
        checkCells(reloaded, kind, Reader === ExcelJS ? ids.map(() => 0) : ids);
        readerWriterPairs++;
      }
      modelTransfers++;
    }
  }
}
const summary = `Verified ${modelTransfers} imported model transfers, ${xmlCellsChecked} saved XML cells, and ${readerWriterPairs} cross-reader reloads.`;
console.log(
  referenceOnly
    ? `${summary} ExcelJS 4.4.0 writes built-in ID 0 for imported accounting and regional formats.`
    : `${summary} ExcelTS preserves all ${accountingIds.length + localeIds.length} distinct accounting and regional IDs.`,
);
