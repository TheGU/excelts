#!/usr/bin/env node
// Compare whole-row and whole-column print areas across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-print-axes.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const areas = [
  {
    name: 'Columns',
    compact: 'C:E',
    address: 'C1:E1048576',
    xml: '$C:$E',
    absolute: '$C$1:$E$1048576',
    malformed: 'CNaN:ENaN',
    value: 'column',
  },
  {
    name: 'Rows',
    compact: '1:3',
    address: 'A1:XFD3',
    xml: '$1:$3',
    absolute: '$A$1:$XFD$3',
    malformed: 'NaN:NaN',
    value: 'row',
  },
];
const label = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function makeBook(Library) {
  const book = new Library.Workbook();
  for (const area of areas) {
    const sheet = book.addWorksheet(area.name);
    sheet.pageSetup.printArea = area.compact;
    sheet.getCell('A1').value = area.value;
  }
  return book;
}

function checkLive(book, context, field) {
  for (const area of areas) {
    const sheet = book.getWorksheet(area.name);
    assert.equal(sheet.pageSetup.printArea, area[field], `${context} ${area.name} printArea`);
    assert.equal(sheet.getCell('A1').value, area.value, `${context} ${area.name} value`);
    assert.equal(sheet.rowCount, 1, `${context} ${area.name} rowCount`);
    assert.equal(sheet.columnCount, 1, `${context} ${area.name} columnCount`);
  }
}

function checkXml(bytes, context, writer, compact = false) {
  const parts = unzipSync(new Uint8Array(bytes));
  const workbook = strFromU8(parts['xl/workbook.xml']).replaceAll('&apos;', "'");
  const names = [
    ...workbook.matchAll(/<definedName name="_xlnm\.Print_Area"[^>]*>([^<]+)<\/definedName>/g),
  ];
  assert.equal(names.length, areas.length, context);
  for (const [i, area] of areas.entries()) {
    // ExcelJS marks only the column absolute on ordinary cell rectangles.
    const ref = compact
      ? area.xml
      : writer === ExcelJS
        ? area.absolute.replaceAll(/\$(?=\d)/g, '')
        : area.absolute;
    assert.equal(names[i][1], `'${area.name}'!${ref}`, `${context} ${area.name} print name`);
    const xml = strFromU8(parts[`xl/worksheets/sheet${i + 1}.xml`]);
    assert.equal(xml.match(/<c\b/g)?.length, 1, `${context} ${area.name} cell count`);
    assert.match(xml, /<c\b[^>]*r="A1"/, `${context} ${area.name} one cell`);
  }
}

async function streamBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter();
  for (const area of areas) {
    const sheet = book.addWorksheet(area.name, { pageSetup: { printArea: area.compact } });
    sheet.addRow([area.value]).commit();
    sheet.commit();
  }
  await book.commit();
  return book.stream.read();
}

let modelTransfers = 0;
let documentReads = 0;
let secondSaves = 0;
if (ExcelTS) {
  for (const Library of libraries) {
    for (const stage of ['fresh', 'written']) {
      const original = makeBook(Library);
      if (stage === 'written') {
        const bytes = await original.xlsx.writeBuffer();
        // Use the written model without reloading, so compact spellings remain observable.
        assert.ok(bytes.byteLength > 0);
      }
      for (const kind of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (kind === 'workbook') target.model = structuredClone(original.model);
        else
          for (const area of areas)
            target.addWorksheet(area.name).model = structuredClone(
              original.getWorksheet(area.name).model,
            );
        checkLive(target, `${label(Library)} ${stage} ${kind} transfer`, 'compact');
        modelTransfers++;
      }
    }
  }
}

for (const Writer of libraries) {
  const outputs = [
    [`${label(Writer)} document`, await makeBook(Writer).xlsx.writeBuffer()],
    [`${label(Writer)} streaming`, await streamBytes(Writer)],
  ];
  for (const [source, bytes] of outputs) {
    checkXml(bytes, source, Writer, Writer === ExcelJS);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const malformed = Reader === ExcelJS && Writer === ExcelJS;
      checkLive(loaded, `${source} -> ${label(Reader)}`, malformed ? 'malformed' : 'address');
      documentReads++;
      if (!malformed) {
        const saved = await loaded.xlsx.writeBuffer();
        checkXml(saved, `${source} -> ${label(Reader)} second save`, Reader);
        for (const Final of libraries) {
          const finalBook = await new Final.Workbook().xlsx.load(saved);
          checkLive(finalBook, `${source} -> ${label(Reader)} -> ${label(Final)}`, 'address');
          secondSaves++;
        }
      }
    }
  }
}
console.log(
  `Verified whole-axis print areas: ${modelTransfers} model transfers, ${documentReads} document reads, ${secondSaves} second saves.`,
);
