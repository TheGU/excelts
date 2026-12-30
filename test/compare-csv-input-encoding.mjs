#!/usr/bin/env node
// Compare CSV input byte encodings and XLSX reloads in ExcelJS and ExcelTS.
// Usage: node test/compare-csv-input-encoding.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const cases = [
  ...[
    ['hex', 'fbfffd0aff'],
    ['base64', '+//9Cv8='],
    ['base64url', '-__9Cv8'],
  ].map(([encoding, value]) => ({
    name: encoding,
    encoding,
    bytes: Buffer.from([251, 255, 253, 10, 255]),
    rows: [[value]],
  })),
  {
    name: 'ascii',
    encoding: 'AsCiI',
    bytes: Buffer.from([0xc1, 0xe2, 0x2c, 0xb3]),
    rows: [['Ab', 3]],
  },
  {
    name: 'latin1',
    encoding: 'LaTiN1',
    bytes: Buffer.from([0x80, 0x2c, 0x85, 0x2c, 0x9f]),
    rows: [['\u0080', '\u0085', '\u009f']],
  },
  {
    name: 'binary',
    encoding: 'BiNaRy',
    bytes: Buffer.from([0x80, 0x2c, 0x85, 0x2c, 0x9f]),
    rows: [['\u0080', '\u0085', '\u009f']],
  },
  ...['utf16le', 'utf-16le', 'ucs2', 'ucs-2'].map((encoding) => ({
    name: encoding,
    encoding,
    bytes: Buffer.from('Name,Value\n李,😀\nCount,42', 'utf16le'),
    rows: [
      ['Name', 'Value'],
      ['李', '😀'],
      ['Count', 42],
    ],
  })),
];

function check(sheet, item, source) {
  assert.equal(sheet.rowCount, item.rows.length, source);
  const rows = item.rows.map((_, i) => sheet.getRow(i + 1).values.slice(1));
  assert.deepEqual(rows, item.rows, `${item.name}/${source}`);
}

let transfers = 0;
async function probe(Lib) {
  const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-input-encoding-'));
  try {
    for (const item of cases) {
      const options = { parserOptions: { encoding: item.encoding } };
      const streamBook = new Lib.Workbook();
      const stream = await streamBook.csv.read(
        Readable.from([...item.bytes].map((byte) => Buffer.from([byte]))),
        options,
      );
      const file = join(dir, `${item.name}.csv`);
      await writeFile(file, item.bytes);
      const fileBook = new Lib.Workbook();
      const fromFile = await fileBook.csv.readFile(file, options);
      for (const [source, sheet] of [
        ['stream', stream],
        ['file', fromFile],
      ]) {
        check(sheet, item, source);
        if (source === 'stream' && item.name === 'utf16le') {
          const mapped = await new Lib.Workbook().csv.read(Readable.from([item.bytes]), {
            ...options,
            map(value, index) {
              return index === 1 ? `${value}!` : value;
            },
          });
          assert.equal(mapped.getRow(2).getCell(2).value, '😀!');
        }
        const sourceBook = source === 'stream' ? streamBook : fileBook;
        const xlsx = await sourceBook.xlsx.writeBuffer();
        for (const Reader of libraries) {
          const loaded = await new Reader.Workbook().xlsx.load(xlsx);
          check(loaded.worksheets[0], item, source + '/xlsx');
          transfers++;
        }
      }
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

for (const Lib of libraries) await probe(Lib);
console.log(
  `Verified ${cases.length} CSV byte encodings, file and byte-split stream reads, mapping and ${transfers} XLSX transfers`,
);
