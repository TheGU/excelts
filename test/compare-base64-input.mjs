#!/usr/bin/env node
// Compare XLSX Base64 document inputs with ExcelJS 4.4.0.
// Usage: node test/compare-base64-input.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const name = (Lib) => (Lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');

const sourceBook = new ExcelJS.Workbook();
const sourceSheet = sourceBook.addWorksheet('Inputs');
sourceSheet.mergeCells('A1:B1');
sourceSheet.getCell('A1').value = 'Base64 workbook';
sourceSheet.getCell('A1').font = { bold: true, color: { argb: 'FF123456' } };
sourceSheet.getCell('A2').value = 'answer';
sourceSheet.getCell('B2').value = { formula: '40+2', result: 42 };
sourceSheet.getCell('B2').numFmt = '0.00';
const original = Buffer.from(await sourceBook.xlsx.writeBuffer());

const encodings = [
  ['standard', original.toString('base64')],
  ['unpadded', original.toString('base64').replace(/=+$/, '')],
  [
    'wrapped',
    original
      .toString('base64')
      .replace(/.{1,64}/g, '$&\n')
      .trim(),
  ],
  [
    'URL-safe',
    original.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''),
  ],
];

function snapshot(book) {
  const sheet = book.getWorksheet('Inputs');
  return {
    values: ['A1', 'A2', 'B2'].map((address) => sheet.getCell(address).value),
    merge: sheet.getCell('B1').isMerged,
    font: sheet.getCell('A1').font,
    numFmt: sheet.getCell('B2').numFmt,
  };
}
const expected = snapshot(await new ExcelJS.Workbook().xlsx.load(original));
assert.equal(expected.values[2].formula, '40+2');
assert.equal(expected.values[2].result, 42);
assert.equal(expected.merge, true);

async function load(Lib, kind, value, file) {
  const book = new Lib.Workbook();
  if (kind === 'load-text') await book.xlsx.load(value, { base64: true });
  else if (kind === 'load-buffer') await book.xlsx.load(Buffer.from(value), { base64: true });
  else if (kind === 'read-stream') await book.xlsx.read(Readable.from(value), { base64: true });
  else await book.xlsx.readFile(file, { base64: true });
  return book;
}

let reads = 0;
let saves = 0;
const dir = await mkdtemp(join(tmpdir(), 'excelts-base64-'));
try {
  for (const [encoding, text] of encodings) {
    const bytes = Buffer.from(text, 'ascii');
    const split = [bytes.subarray(0, 17), bytes.subarray(17, 113), bytes.subarray(113)];
    const file = join(dir, `${encoding}.xlsx.b64`);
    await writeFile(file, bytes);
    assert.deepEqual(await readFile(file), bytes);
    for (const kind of ['load-text', 'load-buffer', 'read-stream', 'read-file']) {
      const value = kind === 'load-text' ? text : kind === 'load-buffer' ? bytes : split;
      for (const Reader of libraries) {
        const label = `${encoding}/${kind}/${name(Reader)}`;
        const loaded = await load(Reader, kind, value, file);
        assert.deepEqual(snapshot(loaded), expected, `${label} initial`);
        reads++;
        const saved = Buffer.from(await loaded.xlsx.writeBuffer());
        for (const Final of libraries) {
          const reloaded = await new Final.Workbook().xlsx.load(saved);
          assert.deepEqual(snapshot(reloaded), expected, `${label} second save -> ${name(Final)}`);
          saves++;
        }
      }
    }
  }
} finally {
  await rm(dir, { recursive: true, force: true });
}
console.log(
  `Verified ${reads} Base64 input reads and ${saves} second-save reads across ${encodings.length} encodings`,
);
