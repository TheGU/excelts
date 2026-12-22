#!/usr/bin/env node
// Compare the browser script-tag bundles without importing either package.
// Usage: node test/compare-browser-examples.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { browserTransfers } from './browser-transfers.mjs';
import { browserScript } from './browser-vm.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const referenceOnly = process.argv.slice(3).includes('--reference');
assert.deepEqual(
  process.argv.slice(3).filter((argument) => argument !== '--reference'),
  [],
  'The only supported option is --reference',
);
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const libraries = [];
for (const suffix of ['.js', '.min.js', '.bare.js', '.bare.min.js']) {
  libraries.push(browserScript(requireRef.resolve('exceljs/dist/exceljs' + suffix), 'ExcelJS'));
  if (!referenceOnly)
    libraries.push(browserScript(resolve(import.meta.dirname, '../dist/excelts' + suffix)));
}

const transfers = await browserTransfers(libraries);
const expectedTransfers = referenceOnly ? 16 : 64;
assert.equal(transfers, expectedTransfers);
console.log(
  `Verified ${libraries.length} isolated script globals and ${transfers} document XLSX transfers${referenceOnly ? ' (ExcelJS reference)' : ''}`,
);
