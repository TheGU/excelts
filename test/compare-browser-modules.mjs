#!/usr/bin/env node
// Compare CommonJS and AMD loading of the browser bundles.
// Usage: node test/compare-browser-modules.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { browserScript } from './browser-vm.mjs';
import { browserTransfers } from './browser-transfers.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const referenceOnly = process.argv.slice(3).includes('--reference');
assert.deepEqual(
  process.argv.slice(3).filter((argument) => argument !== '--reference'),
  [],
  'The only supported option is --reference',
);
const requireRef = createRequire(resolve(prefix, 'package.json'));
const requireSelf = createRequire(import.meta.url);
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const libraries = [];
function addModules(require, path, name) {
  const before = globalThis[name];
  const api = require(path);
  assert.equal(typeof api.Workbook, 'function', path + ' must export Workbook');
  assert.equal(globalThis[name], before, path + ' changed the global');
  libraries.push({ api, Bytes: Uint8Array, filename: path + ' (CommonJS)' });
  const amd = browserScript(require.resolve(path), name, 'amd');
  libraries.push({ ...amd, filename: path + ' (AMD)' });
}

for (const suffix of ['.js', '.min.js', '.bare.js', '.bare.min.js']) {
  addModules(requireRef, 'exceljs/dist/exceljs' + suffix, 'ExcelJS');
  if (!referenceOnly) addModules(requireSelf, '@thegu/excelts/dist/excelts' + suffix, 'ExcelTS');
}
const transfers = await browserTransfers(libraries);
assert.equal(transfers, referenceOnly ? 64 : 256);
console.log(
  `Verified ${libraries.length} CommonJS and AMD instances and ${transfers} document XLSX transfers`,
);
