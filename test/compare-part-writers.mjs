#!/usr/bin/env node
// Paired probe for the low-level XLSX part writer protocol.
// Usage: node test/compare-part-writers.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import sax from 'sax';
import { createRequire } from 'node:module';
import { strFromU8, strToU8, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(`${refPath}/package.json`);
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const sheets = ['North & <South>', 'Second "Sheet"'];
const fixedDate = new Date('2024-03-02T12:34:56Z');

function makeBook(lib) {
  const book = new lib.Workbook();
  Object.assign(book, {
    creator: 'Writer & <Probe>',
    lastModifiedBy: 'Editor "One"',
    title: 'Title < & "quoted"',
    subject: 'Subject & detail',
    description: 'Line one & <two>',
    keywords: 'alpha, beta',
    category: 'Probe <category>',
    company: 'Example & Co',
    manager: 'A. Person',
    created: fixedDate,
    modified: fixedDate,
  });
  const first = book.addWorksheet(sheets[0]);
  const second = book.addWorksheet(sheets[1]);
  first.getCell('A1').value = 'A & < B';
  first.getCell('A1').font = { bold: true, color: { argb: 'FFFF0000' } };
  first.getCell('B1').value = fixedDate;
  first.getCell('B1').numFmt = 'yyyy-mm-dd hh:mm:ss';
  first.getCell('A2').value = 42;
  first.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF00FF00' } };
  second.getCell('A1').value = 'Second sheet';
  second.getCell('A1').font = { italic: true };
  return book;
}

const methods = [
  'addContentTypes',
  'addOfficeRels',
  'addWorkbookRels',
  'addWorksheets',
  'addSharedStrings',
  'addDrawings',
  'addTables',
  'addThemes',
  'addStyles',
  'addMedia',
  'addApp',
  'addCore',
  'addWorkbook',
];

async function writeParts(lib) {
  const book = makeBook(lib);
  const xlsx = book.xlsx;
  const model = book.model;
  xlsx.prepareModel(model, {});
  const entries = {};
  const zip = {
    append(xml, { name }) {
      entries[name] = typeof xml === 'string' ? strToU8(xml) : new Uint8Array(xml);
    },
  };
  for (const method of methods) {
    assert.equal(typeof xlsx[method], 'function', `${method} exists`);
    await xlsx[method](zip, model);
  }
  assert.match(strFromU8(entries['xl/theme/theme1.xml']), /4F81BD/);
  const bytes = zipSync(entries);
  const loaded = new lib.Workbook();
  await loaded.xlsx.load(bytes);
  return { bytes, entries, loaded };
}

// XML text may represent a double quote literally or as an entity.
function records(bytes, tag) {
  const parser = sax.parser(true);
  const records = [];
  let current;
  parser.onopentag = ({ name, attributes }) => {
    if (name === tag) current = { attributes, text: '' };
  };
  parser.ontext = (text) => {
    if (current) current.text += text;
  };
  parser.onclosetag = (name) => {
    if (name === tag) {
      records.push(current);
      current = undefined;
    }
  };
  parser.write(strFromU8(bytes)).close();
  return records;
}
function rootRelationships(xml) {
  return records(xml, 'Relationship')
    .map(({ attributes: { Type: type, Target: target } }) => ({ type, target }))
    .sort((a, b) => a.type.localeCompare(b.type));
}

function verify(result) {
  const { entries, loaded } = result;
  const roots = rootRelationships(entries['_rels/.rels']);
  assert.deepEqual(
    roots,
    [
      {
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
        target: 'xl/workbook.xml',
      },
      {
        type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
        target: 'docProps/core.xml',
      },
      {
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
        target: 'docProps/app.xml',
      },
    ].sort((a, b) => `${a.type}|${a.target}`.localeCompare(`${b.type}|${b.target}`)),
  );
  const app = entries['docProps/app.xml'];
  assert.deepEqual(
    records(app, 'vt:lpstr').map(({ text }) => text),
    ['Worksheets', ...sheets],
  );
  assert.equal(records(app, 'Company')[0].text, 'Example & Co');
  assert.equal(records(app, 'Manager')[0].text, 'A. Person');
  assert.equal(loaded.creator, 'Writer & <Probe>');
  assert.equal(loaded.title, 'Title < & "quoted"');
  assert.equal(loaded.created.toISOString(), fixedDate.toISOString());
  assert.deepEqual(
    loaded.worksheets.map((sheet) => sheet.name),
    sheets,
  );
  assert.equal(loaded.getWorksheet(sheets[0]).getCell('A1').value, 'A & < B');
  assert.equal(loaded.getWorksheet(sheets[0]).getCell('A2').value, 42);
  assert.equal(loaded.getWorksheet(sheets[1]).getCell('A1').value, 'Second sheet');
  assert.equal(loaded.getWorksheet(sheets[0]).getCell('A1').font.bold, true);
  assert.equal(loaded.getWorksheet(sheets[0]).getCell('A2').fill.fgColor.argb, 'FF00FF00');
  assert.equal(loaded.getWorksheet(sheets[1]).getCell('A1').font.italic, true);
  assert.equal(
    loaded.getWorksheet(sheets[0]).getCell('B1').value.toISOString(),
    fixedDate.toISOString(),
  );
}

const reference = await writeParts(ExcelJS);
verify(reference);
if (referenceOnly) {
  console.log('ExcelJS reference part writer probe passed');
} else {
  const ExcelTS = await import('@thegu/excelts');
  const actual = await writeParts(ExcelTS);
  verify(actual);
  for (const [source, reader] of [
    [reference, ExcelTS],
    [actual, ExcelJS],
  ]) {
    const loaded = new reader.Workbook();
    await loaded.xlsx.load(source.bytes);
    verify({ ...source, loaded });
  }
  console.log(
    'ExcelJS and ExcelTS assembled packages preserve metadata, relationships, cells and styles in both readers',
  );
}
