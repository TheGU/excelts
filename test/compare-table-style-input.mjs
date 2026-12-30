#!/usr/bin/env node
// Compare shared table style inputs and default appearance flags.
// Usage: node test/compare-table-style-input.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const flags = ['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'];

function create(Lib, style) {
  const workbook = new Lib.Workbook();
  const sheet = workbook.addWorksheet('Inventory');
  const table = sheet.addTable({
    name: 'Stock',
    ref: 'A1',
    columns: [{ name: 'Qty' }],
    rows: [[2]],
    style,
  });
  return { workbook, sheet, table };
}

function expectedFlags(overrides = {}) {
  return Object.fromEntries(flags.map((flag) => [flag, overrides[flag] ?? false]));
}

function assertTable(book, expected, label, header = 'Qty') {
  const sheet = book.getWorksheet('Inventory');
  assertStyle(book, 'Stock', expected, label);
  assert.equal(sheet.getCell('A1').value, header, `${label}: header`);
  assert.equal(sheet.getCell('A2').value, 2, `${label}: row`);
}

function assertStyle(book, name, expected, label) {
  const table = book.getWorksheet('Inventory').getTable(name);
  assert.ok(table, `${label}: ${name} table exists`);
  assert.equal(table.model.style.theme, 'TableStyleDark5', `${label}: theme`);
  assert.deepEqual(Object.fromEntries(flags.map((flag) => [flag, table[flag]])), expected, label);
}

let transfers = 0;
let secondSaves = 0;
const temp = await mkdtemp(join(tmpdir(), 'excelts-table-style-'));
try {
  for (const Writer of libraries) {
    const style = { theme: 'TableStyleDark5', showColumnStripes: true };
    const { workbook, sheet, table } = create(Writer, style);
    const secondTable = sheet.addTable({
      name: 'Reserve',
      ref: 'C1',
      columns: [{ name: 'Qty' }],
      rows: [[3]],
      style,
    });
    assert.deepEqual(
      Object.fromEntries(flags.map((flag) => [flag, style[flag]])),
      expectedFlags({ showColumnStripes: true }),
      'creation supplies style defaults and preserves supplied values',
    );
    assert.deepEqual(
      Object.fromEntries(flags.map((flag) => [flag, table[flag]])),
      expectedFlags({ showColumnStripes: true }),
      'table exposes style defaults',
    );

    // A caller edit to the supplied style and a table flag edit both take effect
    // in the next export, before a table commit.
    style.showFirstColumn = true;
    assert.equal(secondTable.showFirstColumn, true, 'second table observes shared style edit');
    table.showLastColumn = true;
    const initialFlags = expectedFlags({
      showFirstColumn: true,
      showLastColumn: true,
      showColumnStripes: true,
    });
    const initialPath = join(
      temp,
      `${Writer === ExcelJS ? 'exceljs' : 'excelts'}-${transfers}.xlsx`,
    );
    await workbook.xlsx.writeFile(initialPath);
    for (const Reader of libraries) {
      const copy = new Reader.Workbook();
      await copy.xlsx.readFile(initialPath);
      assertTable(copy, initialFlags, 'initial file export');
      assertStyle(copy, 'Reserve', initialFlags, 'shared style file export');
      transfers++;
    }

    // Layout commits must not discard appearance edits that are still pending.
    table.getColumn(0).name = 'Quantity';
    table.commit();
    assert.equal(sheet.getCell('A1').value, 'Quantity');
    style.showRowStripes = true;
    const afterLayoutFlags = expectedFlags({
      showFirstColumn: true,
      showLastColumn: true,
      showRowStripes: true,
      showColumnStripes: true,
    });
    const second = await workbook.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(second);
      assertTable(copy, afterLayoutFlags, 'after layout change', 'Quantity');
      assertStyle(copy, 'Reserve', afterLayoutFlags, 'shared style after layout change');
      const again = await copy.xlsx.writeBuffer();
      for (const FinalReader of libraries) {
        const final = await new FinalReader.Workbook().xlsx.load(again);
        assertTable(final, afterLayoutFlags, 'second save', 'Quantity');
        assertStyle(final, 'Reserve', afterLayoutFlags, 'second save shared style');
        secondSaves++;
      }
    }
  }

  // ExcelJS cannot add defaults to an immutable sparse style. ExcelTS accepts
  // the same input by keeping its completed style in an editable fallback.
  const sparse = Object.freeze({ theme: 'TableStyleDark5', showColumnStripes: true });
  assert.throws(() => create(ExcelJS, sparse), TypeError, 'ExcelJS frozen sparse style behavior');
  if (ExcelTS) {
    const { workbook, table } = create(ExcelTS, sparse);
    table.showFirstColumn = true;
    const bytes = await workbook.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assertTable(
        loaded,
        expectedFlags({ showFirstColumn: true, showColumnStripes: true }),
        'frozen sparse fallback',
      );
    }
  }

  // A complete frozen input needs no default additions and works in both.
  const full = Object.freeze({
    theme: 'TableStyleDark5',
    showFirstColumn: false,
    showLastColumn: false,
    showRowStripes: false,
    showColumnStripes: true,
  });
  for (const Writer of libraries) {
    const { workbook, table } = create(Writer, full);
    if (Writer === ExcelJS) {
      assert.throws(
        () => {
          table.showFirstColumn = true;
        },
        TypeError,
        'ExcelJS cannot mutate a fully frozen style',
      );
    }
    const bytes = await workbook.xlsx.writeBuffer();
    for (const Reader of libraries) {
      assertTable(
        await new Reader.Workbook().xlsx.load(bytes),
        expectedFlags({ showColumnStripes: true }),
        'frozen complete style',
      );
    }
  }
} finally {
  await rm(temp, { recursive: true, force: true });
}

console.log(
  `Verified ${transfers} file transfers and ${secondSaves} second reads plus frozen style inputs`,
);
