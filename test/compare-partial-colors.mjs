#!/usr/bin/env node
// Compare Partial<Color> style inputs across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-partial-colors.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const name = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const expected = [{}, { argb: 'FF112233', theme: 3 }];

function populate(sheet) {
  for (let i = 0; i < expected.length; i++) {
    const cell = sheet.getCell(i + 1, 1);
    cell.value = `partial-${i}`;
    cell.font = { color: { ...expected[i] } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { ...expected[i] } };
    cell.border = { top: { style: 'thin', color: { ...expected[i] } } };
  }
}

function checkCell(cell, i, label, colors) {
  assert.equal(cell.value, `partial-${i}`, `${label} value ${i}`);
  assert.deepEqual(cell.font.color, colors[i], `${label} font color ${i}`);
  assert.deepEqual(cell.fill.fgColor, colors[i], `${label} fill color ${i}`);
  assert.deepEqual(cell.border.top.color, colors[i], `${label} border color ${i}`);
}

function check(sheet, label, colors = expected) {
  for (let i = 0; i < expected.length; i++) checkCell(sheet.getCell(i + 1, 1), i, label, colors);
}

// ExcelJS drops automatic colors on read. Only ExcelTS can carry them into a second save.
function decoded(Reader, automatic = true) {
  return [Reader === ExcelTS && automatic ? { auto: true } : undefined, { argb: 'FF112233' }];
}

function fresh(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Colors');
  populate(sheet);
  check(sheet, `${name(Library)} fresh`);
  return book;
}

async function streamingBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Colors');
  populate(sheet);
  check(sheet, `${name(Library)} streaming live`);
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

function checkXml(bytes, label, autoCount = 3) {
  const files = unzipSync(new Uint8Array(bytes));
  const styles = new TextDecoder().decode(files['xl/styles.xml']);
  assert.equal((styles.match(/auto="1"/g) || []).length, autoCount, `${label} has auto colors`);
  assert.equal((styles.match(/rgb="FF112233"/g) || []).length, 3, `${label} has ARGB colors`);
  const sheet = new TextDecoder().decode(files['xl/worksheets/sheet1.xml']);
  assert.match(sheet, /<c r="A1"/);
  assert.match(sheet, /<c r="A2"/);
}

let modelTransfers = 0;
let documentReads = 0;
let streamingReads = 0;
let secondSaves = 0;
if (ExcelTS)
  for (const Library of libraries) {
    for (const stage of ['fresh', 'written', 'reloaded']) {
      const original = fresh(Library);
      const bytes = stage === 'fresh' ? undefined : await original.xlsx.writeBuffer();
      const source =
        stage === 'reloaded' ? await new Library.Workbook().xlsx.load(bytes) : original;
      for (const mode of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (mode === 'workbook') target.model = structuredClone(source.model);
        else
          target.addWorksheet('Colors').model = structuredClone(
            source.getWorksheet('Colors').model,
          );
        check(
          target.getWorksheet('Colors'),
          `${name(Library)} ${stage} ${mode} model`,
          stage === 'reloaded' ? decoded(Library) : expected,
        );
        modelTransfers++;
      }
    }
  }
for (const Writer of libraries) {
  for (const [kind, bytes] of [
    ['document', await fresh(Writer).xlsx.writeBuffer()],
    ['streaming', await streamingBytes(Writer)],
  ]) {
    const label = `${name(Writer)} ${kind}`;
    checkXml(bytes, label);
    for (const Reader of libraries) {
      const path = `${label} -> ${name(Reader)}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      check(loaded.getWorksheet('Colors'), path, decoded(Reader));
      documentReads++;
      const streamReader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
        styles: 'cache',
        sharedStrings: 'cache',
      });
      const seen = [];
      for await (const sheet of streamReader) {
        for await (const row of sheet) {
          seen.push(row.number);
          checkCell(row.getCell(1), row.number - 1, `${path} stream`, decoded(Reader));
        }
      }
      assert.deepEqual(seen, [1, 2]);
      streamingReads++;
      const saved = await loaded.xlsx.writeBuffer();
      checkXml(saved, `${path} second save`, Reader === ExcelTS ? 3 : 0);
      for (const Final of libraries) {
        const finalBook = await new Final.Workbook().xlsx.load(saved);
        check(
          finalBook.getWorksheet('Colors'),
          `${path} -> ${name(Final)}`,
          decoded(Final, Reader === ExcelTS),
        );
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified Partial<Color> values: ${modelTransfers} model transfers, ${documentReads} document reads, ${streamingReads} streaming reads, ${secondSaves} second saves.`,
);
