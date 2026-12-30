#!/usr/bin/env node
// Compare whole-row and whole-column internal hyperlinks across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-axis-links.mjs /tmp/excelts-reference [--reference]
// Needs openpyxl for python3. ExcelTS writes a location without a relationship, as Excel
// does. ExcelJS 4.4.0 reads no link from that form, so openpyxl reads it instead.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const links = [
  { hyperlink: '#One!C:E', text: 'Columns', tooltip: 'Column target' },
  { hyperlink: '#Two!1:3', text: 'Rows', tooltip: 'Row target' },
  { hyperlink: "#'One'!$C:$E", text: 'Absolute columns', tooltip: 'Absolute column target' },
  { hyperlink: '#$1:$3', text: 'Absolute rows', tooltip: 'Absolute row target' },
  { hyperlink: '#C:E', text: 'Local columns', tooltip: 'Local column target' },
  { hyperlink: '#1:3', text: 'Local rows', tooltip: 'Local row target' },
];
const label = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function makeBook(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Index');
  links.forEach((link, i) => (sheet.getCell(1, i + 1).value = { ...link }));
  book.addWorksheet('One');
  book.addWorksheet('Two');
  return book;
}

function check(book, context, missingTooltip = false) {
  const sheet = book.getWorksheet('Index');
  for (const [i, link] of links.entries()) {
    const cell = sheet.getCell(1, i + 1);
    const expected = missingTooltip ? { text: link.text, hyperlink: link.hyperlink } : link;
    assert.deepEqual(cell.value, expected, `${context} ${link.hyperlink} value`);
    assert.equal(cell.hyperlink, link.hyperlink, `${context} ${link.hyperlink} spelling`);
    assert.equal(cell.text, link.text, `${context} ${link.hyperlink} text`);
    if (!missingTooltip)
      assert.equal(cell.value.tooltip, link.tooltip, `${context} ${link.hyperlink} tooltip`);
  }
}

function checkXml(bytes, context, plain, missingTooltips = false) {
  const parts = unzipSync(bytes);
  const xml = strFromU8(parts['xl/worksheets/sheet1.xml']).replaceAll('&apos;', "'");
  const rels = strFromU8(
    parts['xl/worksheets/_rels/sheet1.xml.rels'] ?? new Uint8Array(),
  ).replaceAll('&apos;', "'");
  const hyperlinkElements = [...xml.matchAll(/<hyperlink\b[^>]*\/>/g)].map((match) => match[0]);
  assert.equal(hyperlinkElements.length, links.length, `${context} hyperlink elements`);
  for (const [i, link] of links.entries()) {
    const ref = `${String.fromCharCode(65 + i)}1`;
    const hyperlinkXml = hyperlinkElements.find((element) => element.includes(`ref="${ref}"`));
    assert.ok(hyperlinkXml, `${context} hyperlink ${ref}`);
    if (plain) {
      assert.ok(
        hyperlinkXml.includes(`location="${link.hyperlink.slice(1)}"`),
        `${context} ${link.hyperlink}`,
      );
      assert.doesNotMatch(hyperlinkXml, /r:id=/, `${context} ${ref} relationship`);
    } else
      assert.ok(
        hyperlinkXml.includes(`location="${link.hyperlink}"`) ||
          (hyperlinkXml.includes('r:id=') && rels.includes(`Target="${link.hyperlink}"`)),
        `${context} ${link.hyperlink}`,
      );
    assert.equal(
      hyperlinkXml.match(/tooltip="([^"]*)"/)?.[1],
      missingTooltips ? undefined : link.tooltip,
      `${context} ${ref} tooltip`,
    );
  }
}

function openpyxl(bytes, context) {
  const code = [
    'import io, json, sys, openpyxl',
    'sheet = openpyxl.load_workbook(io.BytesIO(sys.stdin.buffer.read()))["Index"]',
    'links = [c.hyperlink for c in sheet[1]]',
    'print(json.dumps([[h.location, h.target] for h in links]))',
  ].join('\n');
  const read = JSON.parse(execFileSync('python3', ['-c', code], { input: bytes }));
  assert.deepEqual(
    read,
    links.map((link) => [link.hyperlink.slice(1), null]),
    `${context} openpyxl`,
  );
}

// ExcelJS keeps the labels of a file in the location form but none of its links.
function checkUnlinked(book, context) {
  const sheet = book.getWorksheet('Index');
  assert.deepEqual(
    links.map((_, i) => sheet.getCell(1, i + 1).value),
    links.map((link) => link.text),
    context,
  );
}

async function streamBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter();
  const sheet = book.addWorksheet('Index');
  sheet.addRow(links.map((link) => ({ ...link }))).commit();
  book.addWorksheet('One');
  book.addWorksheet('Two');
  await book.commit();
  return book.stream.read();
}

let modelImports = 0;
let documentReads = 0;
let secondSaves = 0;
if (ExcelTS) {
  for (const Library of libraries) {
    for (const stage of ['fresh', 'written', 'reloaded']) {
      const original = makeBook(Library);
      const bytes = stage === 'fresh' ? undefined : await original.xlsx.writeBuffer();
      const source =
        stage === 'reloaded' ? await new Library.Workbook().xlsx.load(bytes) : original;
      for (const kind of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (kind === 'workbook') target.model = structuredClone(source.model);
        else {
          target.addWorksheet('Index').model = structuredClone(source.getWorksheet('Index').model);
          target.addWorksheet('One');
          target.addWorksheet('Two');
        }
        check(
          target,
          `${label(Library)} ${stage} ${kind} model import`,
          stage === 'reloaded' && Library === ExcelJS,
        );
        modelImports++;
      }
    }
  }
}

for (const Writer of libraries) {
  for (const [kind, bytes] of [
    ['document', await makeBook(Writer).xlsx.writeBuffer()],
    ['streaming', await streamBytes(Writer)],
  ]) {
    const omitted = Writer === ExcelJS && kind === 'streaming';
    const plain = Writer !== ExcelJS;
    checkXml(bytes, `${label(Writer)} ${kind} XML`, plain, omitted);
    if (plain) openpyxl(bytes, `${label(Writer)} ${kind}`);
    for (const Reader of libraries) {
      const context = `${label(Writer)} ${kind} -> ${label(Reader)}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      documentReads++;
      if (plain && Reader === ExcelJS) {
        checkUnlinked(loaded, context);
        continue;
      }
      const missing = omitted || Reader === ExcelJS;
      check(loaded, context, missing);
      const saved = await loaded.xlsx.writeBuffer();
      const resaved = Reader !== ExcelJS;
      checkXml(saved, `${context} second save`, resaved, missing);
      if (resaved) openpyxl(saved, `${context} second save`);
      for (const Final of libraries) {
        const target = await new Final.Workbook().xlsx.load(saved);
        const final = `${label(Reader)} second save -> ${label(Final)}`;
        if (resaved && Final === ExcelJS) checkUnlinked(target, final);
        else check(target, final, missing || Final === ExcelJS);
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified six whole-axis links: ${modelImports} model imports, ${documentReads} document reads, ${secondSaves} second saves.`,
);
