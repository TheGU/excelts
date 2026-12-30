#!/usr/bin/env node
// Compare notes with no text runs across models and XLSX transfers.
// Usage: node test/compare-empty-notes.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const metadata = {
  margins: { insetmode: 'custom', inset: [0.15, 0.25, 0.35, 0.45] },
  protection: { locked: 'True', lockText: 'False' },
  editAs: 'oneCells',
};
const entries = {
  C2: {},
  D2: { texts: [] },
  E2: { editAs: 'oneCells' },
  F2: '',
  G2: { texts: [{ text: '' }] },
  H2: { ...metadata, texts: [] },
};
const edited = {
  margins: { insetmode: 'custom', inset: [0.15, 0.75, 0.35, 0.45] },
  protection: { locked: 'True', lockText: 'True' },
  editAs: 'twoCells',
};

function populate(book) {
  const sheet = book.addWorksheet('Notes');
  for (const [address, input] of Object.entries(entries)) {
    const cell = sheet.getCell(address);
    cell.value = address;
    cell.note = structuredClone(input);
  }
  // ExcelJS can't serialize an explicit null, so leave its control cell untouched.
  const control = sheet.getCell('I2');
  control.value = 17;
  if (ExcelTS && book instanceof ExcelTS.Workbook) {
    control.note = { texts: [{ text: 'remove me' }] };
    control.note = null;
  }
}

function inspect(book, label, settings = metadata) {
  const sheet = book.getWorksheet('Notes');
  for (const address of Object.keys(entries)) {
    const cell = sheet.getCell(address);
    assert.equal(cell.value, address, label);
    if (address === 'F2' || address === 'G2') assert.equal(cell.note, '', label);
    else assert.deepEqual(cell.note?.texts, [], label + ' ' + address);
  }
  assert.equal(sheet.getCell('E2').note.editAs, 'oneCells', label);
  const { margins, protection, editAs } = sheet.getCell('H2').note;
  assert.deepEqual({ margins, protection, editAs }, settings, label);
  assert.equal(sheet.getCell('I2').value, 17, label);
  assert.ok(sheet.getCell('I2').note == null, label);
}

let transfers = 0;
async function models(source, label) {
  if (referenceOnly) return;
  for (const kind of ['worksheet', 'workbook']) {
    const copy = new ExcelTS.Workbook();
    if (kind === 'workbook') copy.model = structuredClone(source.model);
    else copy.addWorksheet('Notes').model = structuredClone(source.getWorksheet('Notes').model);
    const sheet = copy.getWorksheet('Notes');
    for (const address of ['C2', 'D2', 'E2', 'H2'])
      assert.deepEqual(sheet.getCell(address).note?.texts, [], label + ' ' + address);
    const bytes = await copy.xlsx.writeBuffer();
    for (const Reader of libraries)
      inspect(await new Reader.Workbook().xlsx.load(bytes), label + ' ' + kind);
    transfers++;
  }
}

const name = (library) => (library === ExcelJS ? 'ExcelJS' : 'ExcelTS');
for (const Writer of libraries) {
  const source = new Writer.Workbook();
  populate(source);
  await models(source, name(Writer) + ' fresh');
  const bytes = await source.xlsx.writeBuffer();
  await models(source, name(Writer) + ' written');
  const comments = strFromU8(unzipSync(bytes)['xl/comments1.xml']);
  for (const address of ['C2', 'D2', 'E2', 'H2']) {
    assert.match(
      comments,
      new RegExp(`<comment ref="${address}"[^>]*><text(?:\\s*/>|></text>)</comment>`),
    );
  }
  for (const address of ['F2', 'G2']) {
    assert.match(
      comments,
      new RegExp(
        `<comment ref="${address}"[^>]*><text><r><t(?: xml:space="preserve")?(?:\\s*/>|></t>)</r></text></comment>`,
      ),
    );
  }
  assert.doesNotMatch(comments, /ref="I2"/, 'deleted note is absent from comments');
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    const label = name(Writer) + ' -> ' + name(Reader);
    inspect(loaded, label);
    await models(loaded, label + ' loaded');
    const note = loaded.getWorksheet('Notes').getCell('H2').note;
    note.margins.inset[1] = 0.75;
    note.protection.lockText = 'True';
    note.editAs = 'twoCells';
    const second = await loaded.xlsx.writeBuffer();
    for (const Final of libraries)
      inspect(await new Final.Workbook().xlsx.load(second), label + ' -> ' + name(Final), edited);
  }
}
console.log(
  `Verified empty notes, edits and controls across ${libraries.length ** 2} XLSX pairing(s), ${libraries.length ** 3} second read(s) and ${transfers} model transfers.`,
);
