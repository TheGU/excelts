#!/usr/bin/env node
// Compare boolean conditional-formatting operands across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-boolean-rules.mjs /tmp/excelts-reference [--reference]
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
const cases = [
  { address: 'A1', type: 'expression', formulae: [true] },
  { address: 'A2', type: 'expression', formulae: [false] },
  { address: 'A3', type: 'cellIs', operator: 'equal', formulae: [true] },
  { address: 'A4', type: 'cellIs', operator: 'equal', formulae: [false] },
  { address: 'A5', type: 'cellIs', operator: 'between', formulae: [true, false] },
  { address: 'A6', type: 'cellIs', operator: 'between', formulae: [false, true] },
];
const label = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function makeBook(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Rules');
  for (const { address, ...rule } of cases)
    sheet.addConditionalFormatting({ ref: address, rules: [structuredClone(rule)] });
  return book;
}

const textOperands = cases.map(({ formulae }) => formulae.map(String));
function checkRules(book, context, loaded = false) {
  const sheet = book.getWorksheet('Rules');
  assert.equal(sheet.conditionalFormattings.length, cases.length, context);
  for (const [index, { address, type, operator, formulae }] of cases.entries()) {
    const group = sheet.conditionalFormattings.find((entry) => entry.ref === address);
    assert.equal(group?.rules.length, 1, `${context} ${address}`);
    const [rule] = group.rules;
    assert.equal(rule.type, type, context);
    assert.equal(rule.operator, operator, context);
    assert.deepEqual(
      rule.formulae,
      loaded ? textOperands[index] : formulae,
      `${context} ${address} operands`,
    );
  }
}

function checkXml(bytes, context) {
  const parts = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(parts['xl/worksheets/sheet1.xml']);
  const cf = [...xml.matchAll(/<cfRule\b[^>]*>([\s\S]*?)<\/cfRule>/g)].map((match) => match[1]);
  assert.equal(cf.length, cases.length, `${context}: rule count`);
  assert.deepEqual(
    cf.map((body) => [...body.matchAll(/<formula>([^<]*)<\/formula>/g)].map((m) => m[1])),
    textOperands,
    `${context}: lowercase boolean XML`,
  );
}

async function streamBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Rules');
  for (const { address, ...rule } of cases)
    sheet.addConditionalFormatting({ ref: address, rules: [structuredClone(rule)] });
  await book.commit();
  return book.stream.read();
}

let modelTransfers = 0;
let documentReads = 0;
let secondSaves = 0;
if (ExcelTS) {
  for (const Library of libraries) {
    for (const stage of ['fresh', 'written', 'reloaded']) {
      const original = makeBook(Library);
      const bytes = stage === 'fresh' ? undefined : await original.xlsx.writeBuffer();
      const source =
        stage === 'reloaded' ? await new Library.Workbook().xlsx.load(bytes) : original;
      checkRules(source, `${label(Library)} ${stage}`, stage === 'reloaded');
      for (const kind of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (kind === 'workbook') target.model = structuredClone(source.model);
        else
          target.addWorksheet('Rules').model = structuredClone(source.getWorksheet('Rules').model);
        checkRules(target, `${label(Library)} ${stage} ${kind} import`, stage === 'reloaded');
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
    checkXml(bytes, source);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      checkRules(loaded, `${source} -> ${label(Reader)}`, true);
      documentReads++;
      const saved = await loaded.xlsx.writeBuffer();
      checkXml(saved, `${source} -> ${label(Reader)} second save`);
      for (const Final of libraries) {
        const finalBook = await new Final.Workbook().xlsx.load(saved);
        checkRules(finalBook, `${source} -> ${label(Reader)} -> ${label(Final)}`, true);
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified boolean conditional-formatting rules: ${modelTransfers} model transfers, ${documentReads} document reads, ${secondSaves} second saves.`,
);
