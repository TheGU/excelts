#!/usr/bin/env node
// Usage: node test/compare-phonetic-strings.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { strToU8, strFromU8, unzipSync, zipSync } from 'fflate';
import { metadataFirst } from './reader-fixture.mjs';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const guide = '<rPh sb="0" eb="2"><t>とうきょう</t></rPh><phoneticPr fontId="0"/>';
const runs = [
  ['東', true],
  ['京', false],
];

async function fixture(inline) {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Phonetics');
  sheet.getCell('A1').value = '東京';
  sheet.getCell('A2').value = {
    richText: [{ text: '東', font: { bold: true } }, { text: '京' }],
  };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const strings = strFromU8(files['xl/sharedStrings.xml']);
  const entries = [...strings.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => m[1]);
  assert.equal(entries.length, 2);
  if (inline) {
    // ExcelJS uses the string table even with useSharedStrings disabled.
    const path = 'xl/worksheets/sheet1.xml';
    const xml = strFromU8(files[path]).replace(
      /t="s"><v>([01])<\/v>/g,
      (_, index) => 't="inlineStr"><is>' + entries[index] + guide + '</is>',
    );
    assert.equal(xml.match(/<is>/g)?.length, 2);
    files[path] = strToU8(xml);
  } else {
    files['xl/sharedStrings.xml'] = strToU8(strings.replaceAll('</si>', guide + '</si>'));
  }
  return Buffer.from(zipSync(files));
}

function value(cell) {
  const v = cell.value;
  return v?.richText?.map((run) => [run.text, run.font?.bold ?? false]) ?? v;
}

function check(book, missing = false) {
  const sheet = book.getWorksheet('Phonetics');
  assert.deepEqual(
    [value(sheet.getCell('A1')), value(sheet.getCell('A2'))],
    missing ? [undefined, null] : ['東京', runs],
  );
}

let reads = 0,
  saves = 0;
for (const inline of [false, true]) {
  const bytes = await fixture(inline);
  for (const Reader of libraries) {
    const reference = Reader === ExcelJS;
    const book = await new Reader.Workbook().xlsx.load(bytes);
    check(book, reference && inline);
    const input = reference ? metadataFirst(bytes) : bytes;
    const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), {
      styles: 'cache',
      sharedStrings: 'cache',
    });
    const observed = [];
    for await (const sheet of reader)
      for await (const row of sheet) observed.push(value(row.getCell(1)));
    assert.deepEqual(
      observed,
      reference ? ['とうきょう', inline ? 'とうきょう' : runs] : ['東京', runs],
    );
    if (!reference) {
      const saved = await book.xlsx.writeBuffer();
      for (const Next of libraries) {
        check(await new Next.Workbook().xlsx.load(saved));
        saves++;
      }
    }
    reads++;
  }
}
console.log(
  `Checked phonetic strings in ${reads} document and streaming reads and ${saves} second reads`,
);
