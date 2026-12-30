// Compare formula cells that carry a hyperlink, and internal link locations.
// Usage: node test/compare-formula-hyperlinks.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const label = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const path = 'xl/worksheets/sheet1.xml';
const url = (address) => `https://example.test/${address}`;

// Address, stored cell, label and the formula fields of the ExcelJS model.
const cases = [
  ['A1', '<c r="A1"><f>1+2</f><v>3</v></c>', 3, { formula: '1+2' }],
  [
    'B1',
    '<c r="B1"><f t="shared" ref="B1:B2" si="0">A1*2</f><v>6</v></c>',
    6,
    { formula: 'A1*2', shareType: 'shared', ref: 'B1:B2' },
  ],
  [
    'C1',
    '<c r="C1"><f t="array" ref="C1:D1">A1:B1</f><v>3</v></c>',
    3,
    { formula: 'A1:B1', shareType: 'array', ref: 'C1:D1' },
  ],
  ['E1', '<c r="E1"><f>1+1</f></c>', undefined, { formula: '1+1' }],
  ['F1', '<c r="F1" t="e"><f>1/0</f><v>#DIV/0!</v></c>', { error: '#DIV/0!' }, { formula: '1/0' }],
  ['G1', '<c r="G1" t="b"><f>1=1</f><v>1</v></c>', true, { formula: '1=1' }],
  [
    'H1',
    '<c r="H1" s="1"><f>TODAY()</f><v>45000</v></c>',
    new Date(Date.UTC(2023, 2, 15)),
    { formula: 'TODAY()' },
  ],
  ['A2', '<c r="A2" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>', 'ab', { formula: '"a"&"b"' }],
  ['B2', '<c r="B2"><f t="shared" si="0"/><v>8</v></c>', 8, { sharedFormula: 'B1' }],
];

async function sourceBytes() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Data');
  for (const [address] of cases)
    sheet.getCell(address).value = { text: address, hyperlink: url(address), tooltip: 'Open' };
  sheet.getCell('H1').numFmt = 'yyyy-mm-dd';
  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files[path]);
  for (const [address, cell] of cases) {
    const before = new RegExp(`<c r="${address}"[^>]*><v>\\d+</v></c>`);
    assert.match(xml, before, `${address} source string cell`);
    xml = xml.replace(before, () => cell);
  }
  files[path] = strToU8(xml);
  return zipSync(files);
}

// Move a coordinate and its group references together.
function moved(expected, map) {
  return expected.map(([address, xml, text, fields]) => {
    const next = { ...fields };
    if (next.ref) next.ref = next.ref.split(':').map(map).join(':');
    if (next.sharedFormula) next.sharedFormula = map(next.sharedFormula);
    return [map(address), xml, text, next, address];
  });
}

function check(book, lib, context, { expected = cases, formulas = true, tooltips = true } = {}) {
  const sheet = book.getWorksheet('Data');
  for (const [address, , text, fields, source = address] of expected) {
    const at = `${context} ${address}`;
    const cell = sheet.getCell(address);
    assert.equal(cell.type, lib.ValueType.Hyperlink, `${at} type`);
    assert.equal(cell.effectiveType, lib.ValueType.Hyperlink, `${at} effective type`);
    assert.equal(cell.hyperlink, url(source), `${at} target`);
    assert.equal(cell.toCsvString(), url(source), `${at} CSV`);
    // Without a cached result ExcelJS reads undefined and ExcelTS an empty label.
    assert.deepEqual(cell.value.text ?? '', text ?? '', `${at} label`);
    const { model } = cell;
    for (const key of ['formula', 'sharedFormula', 'shareType', 'ref'])
      assert.equal(model[key], formulas ? fields[key] : undefined, `${at} model ${key}`);
    if (lib === ExcelJS) {
      // The public getters of ExcelJS do not show the expression.
      assert.equal(cell.formula, undefined, `${at} formula`);
      assert.equal(cell.result, undefined, `${at} result`);
      continue;
    }
    assert.deepEqual(cell.result, text, `${at} result`);
    assert.equal(cell.value.formula, fields.formula, `${at} value`);
    if (fields.formula) assert.equal(cell.formula, fields.formula, `${at} formula`);
    else assert.ok(cell.formula, `${at} translated formula`);
    assert.equal(cell.value.tooltip, tooltips ? 'Open' : undefined, `${at} tooltip`);
  }
}

const input = await sourceBytes();
const load = (lib, bytes) => new lib.Workbook().xlsx.load(Buffer.from(bytes));
const counts = (bytes) => {
  const xml = strFromU8(unzipSync(bytes)[path]);
  return [xml.match(/<f[ >]/g)?.length ?? 0, xml.match(/<hyperlink /g)?.length ?? 0];
};
let reads = 0;
let edits = 0;
for (const lib of libraries) {
  const book = await load(lib, input);
  check(book, lib, `${label(lib)} read`);
  if (ExcelTS) {
    const copy = new ExcelTS.Workbook();
    copy.model = book.model;
    check(copy, ExcelTS, `${label(lib)} model`, { tooltips: lib === ExcelTS });
    const back = new ExcelJS.Workbook();
    back.model = copy.model;
    check(back, ExcelJS, `${label(lib)} model returned to ExcelJS`);
    reads += 2;
  }
  // ExcelJS writes the label alone, so its second read has lost the formula.
  const saved = await book.xlsx.writeBuffer();
  assert.deepEqual(counts(saved), [lib === ExcelTS ? cases.length : 0, cases.length]);
  for (const Next of lib === ExcelTS ? libraries : [ExcelJS]) {
    const again = await load(Next, saved);
    if (lib === ExcelTS) check(again, Next, `ExcelTS saved -> ${label(Next)}`);
    else assert.equal(again.getWorksheet('Data').getCell('A1').model.formula, undefined);
    reads++;
  }
  reads++;

  for (const [name, edit, map] of [
    ['insert row', (s) => s.spliceRows(1, 0, []), (a) => a[0] + (Number(a[1]) + 1)],
    [
      'insert column',
      (s) => s.spliceColumns(1, 0, []),
      (a) => String.fromCharCode(a.charCodeAt(0) + 1) + a[1],
    ],
    ['duplicate row', (s) => s.duplicateRow(2, 1, true), (a) => a],
  ]) {
    const target = await load(lib, input);
    const sheet = target.getWorksheet('Data');
    edit(sheet);
    const context = `${label(lib)} ${name}`;
    const expected = moved(cases, map);
    if (lib === ExcelJS && map('A1') !== 'A1') {
      // ExcelJS turns a moved link without a label into JSON text.
      const [[address]] = expected.splice(3, 1);
      assert.equal(sheet.getCell(address).value.text, undefined);
      assert.equal(sheet.getCell(address).type, lib.ValueType.String);
    }
    if (name === 'duplicate row') {
      const [text, follower] = expected.slice(-2);
      expected.push(['A3', '', text[2], text[3], 'A2'], ['B3', '', 8, follower[3], 'B2']);
      if (lib === ExcelTS) expected[1][3].ref = 'B1:B3';
      // ExcelJS only copies the public value into a new cell.
      else {
        check(target, lib, context, { expected: expected.splice(-2), formulas: false });
        check(target, lib, context, { expected });
        edits++;
        continue;
      }
    }
    check(target, lib, context, { expected, formulas: lib === ExcelTS });
    edits++;
  }
}

if (ExcelTS) {
  const [reference, actual] = await Promise.all(
    libraries.map(async (lib) => (await load(lib, input)).csv.writeBuffer()),
  );
  assert.equal(new TextDecoder().decode(actual), String(reference));

  // Reconcile the records of the ExcelJS parser with either library.
  const records = [];
  for (const lib of libraries) {
    const { xlsx } = new ExcelJS.Workbook();
    xlsx.reconcile = (model, options) => {
      new lib.Workbook().xlsx.reconcile(model, options);
      const rows = model.worksheets[0].rows;
      records.push(
        rows.flatMap((row) =>
          row.cells.map(({ address, type, text, result, hyperlink, formula, sharedFormula }) => {
            return { address, type, text: text ?? '', result, hyperlink, formula, sharedFormula };
          }),
        ),
      );
    };
    await xlsx.load(Buffer.from(input));
  }
  assert.deepEqual(records[1], records[0]);
  assert.equal(records[0].length, cases.length);

  const source = (await load(ExcelTS, input)).getWorksheet('Data');
  for (const useSharedStrings of [true, false]) {
    const writer = new ExcelTS.stream.xlsx.WorkbookWriter({ useSharedStrings, useStyles: true });
    const sheet = writer.addWorksheet('Data');
    for (const row of [1, 2]) {
      source.getRow(row).eachCell(({ address, value, numFmt }) => {
        sheet.getCell(address).value = value;
        if (numFmt) sheet.getCell(address).numFmt = numFmt;
      });
      sheet.getRow(row).commit();
    }
    await writer.commit();
    const bytes = writer.stream.read();
    assert.deepEqual(counts(bytes), [cases.length, cases.length]);
    for (const Next of libraries) {
      check(await load(Next, bytes), Next, `ExcelTS stream -> ${label(Next)}`);
      reads++;
    }
  }
}

// ExcelJS keeps one half of an assigned pair. ExcelTS keeps both and rejects a second label.
for (const lib of libraries) {
  const cell = new lib.Workbook().addWorksheet('Data').getCell('A1');
  cell.value = { formula: '1+2', result: 3, hyperlink: url('A1') };
  assert.equal(cell.hyperlink, lib === ExcelJS ? undefined : url('A1'));
  assert.equal(cell.formula, '1+2');
  const labelled = { formula: '1+2', result: 3, text: 'Total', hyperlink: url('A1') };
  if (lib === ExcelJS) {
    cell.value = labelled;
    assert.deepEqual(cell.value, { text: 'Total', hyperlink: url('A1') });
  } else assert.throws(() => (cell.value = labelled), TypeError);
}

// Both keep any location behind a relationship. ExcelJS ignores a link without one.
const locations = [
  '#Bad Name!A1',
  '#[file.xlsx]Data!Price',
  '#Data!A:1',
  '#',
  '#Data!' + 'a'.repeat(300),
];
const links = new ExcelJS.Workbook();
links.addWorksheet('Data').addRow(locations.map((hyperlink) => ({ text: 'Jump', hyperlink })));
const related = await links.xlsx.writeBuffer();
const files = unzipSync(related);
let index = 0;
files[path] = strToU8(
  strFromU8(files[path]).replace(/(<hyperlink ref="[^"]*") r:id="[^"]*"[^>]*\/>/g, (_, start) => {
    return `${start} location="${locations[index++].slice(1)}"/>`;
  }),
);
assert.equal(index, locations.length);
const unrelated = zipSync(files);
for (const lib of libraries) {
  for (const bytes of [related, unrelated]) {
    const sheet = (await load(lib, bytes)).getWorksheet('Data');
    const kept = bytes === related || (lib === ExcelTS && bytes === unrelated);
    for (const [i, location] of locations.entries())
      assert.equal(
        sheet.getCell(1, i + 1).hyperlink,
        !kept || (bytes === unrelated && location === '#') ? undefined : location,
        `${label(lib)} location ${location.slice(0, 30)}`,
      );
    reads++;
  }
}
console.log(
  `Verified linked formulas: ${cases.length} cells, ${reads} reads and ${edits} edits (${libraries.map(label).join(', ')})`,
);
