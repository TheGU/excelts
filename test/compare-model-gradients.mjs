#!/usr/bin/env node
// Compare shared gradient records across structured model transfers.
// Usage: node test/compare-model-gradients.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function setup(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('One');
  const stops = [
    { position: 0, color: { argb: 'FF112233' } },
    { position: 1, color: { argb: 'FF445566' } },
  ];
  sheet.getRow(1).values = [1, 2, 3, 4];
  sheet.getCell('A1').fill = {
    type: 'gradient',
    gradient: 'path',
    center: { left: 0.25, top: 0.5 },
    stops,
  };
  sheet.getCell('B1').fill = { type: 'gradient', gradient: 'angle', degree: 40, stops };
  sheet.getCell('C1').fill = {
    type: 'gradient',
    gradient: 'path',
    center: sheet.getCell('A1').fill.center,
    stops: [stops[0], structuredClone(stops[1])],
  };
  sheet.getCell('D1').fill = structuredClone(sheet.getCell('A1').fill);
  return book;
}

function values(book) {
  const sheet = book.getWorksheet('One');
  return ['A1', 'B1', 'C1', 'D1'].map((address) => sheet.getCell(address));
}

function assertIdentity([a, b, c, d], label) {
  assert.equal(a.fill.stops, b.fill.stops, `${label}: A/B stop arrays share identity`);
  assert.equal(a.fill.stops[0], c.fill.stops[0], `${label}: A/C first stop shares identity`);
  assert.equal(a.fill.center, c.fill.center, `${label}: A/C center shares identity`);
  assert.notEqual(a.fill, b.fill, `${label}: A/B fills remain distinct`);
  assert.notEqual(a.fill, c.fill, `${label}: A/C fills remain distinct`);
  assert.notEqual(a.fill.stops, c.fill.stops, `${label}: C has its own stop array`);
  assert.notEqual(a.fill.stops[1], c.fill.stops[1], `${label}: last stops remain distinct`);
  assert.notEqual(a.fill, d.fill, `${label}: D fill is independent`);
  assert.notEqual(a.fill.stops, d.fill.stops, `${label}: D stop array is independent`);
  assert.notEqual(a.fill.center, d.fill.center, `${label}: D center is independent`);
}

function transfer(book, kind) {
  const sheet = book.getWorksheet('One');
  const model = structuredClone(
    kind === 'workbook' ? book.model : kind === 'worksheet' ? sheet.model : sheet.getRow(1).model,
  );
  const tab = kind === 'workbook' ? model.worksheets[0] : model;
  const row = kind === 'row' ? model : tab.rows[0];
  assertIdentity(
    row.cells.map((cell) => cell.style),
    `${kind} snapshot`,
  );
  const copy = new book.constructor();
  if (kind === 'workbook') copy.model = model;
  else {
    copy.addWorksheet('One');
    if (kind === 'worksheet') copy.getWorksheet('One').model = model;
    else copy.getWorksheet('One').getRow(1).model = model;
  }
  assertIdentity(values(copy), `${kind} restored`);
  return copy;
}

function editAndCheck(book, label) {
  const [a, b, c, d] = values(book);
  a.fill.center.left = 0.75;
  a.fill.stops[0].position = 0.1;
  a.fill.stops.splice(1, 0, { position: 0.5, color: { argb: 'FF778899' } });
  assert.equal(b.fill.stops.length, 3, `${label}: array splice reaches B`);
  assert.equal(c.fill.stops.length, 2, `${label}: C array stays separate`);
  assert.equal(c.fill.stops[0].position, 0.1, `${label}: stop edit reaches C`);
  assert.equal(c.fill.center.left, 0.75, `${label}: center edit reaches C`);
  assert.equal(d.fill.stops.length, 2, `${label}: D stops stay unchanged`);
  assert.equal(d.fill.stops[0].position, 0, `${label}: D first stop stays unchanged`);
  assert.equal(d.fill.center.left, 0.25, `${label}: D center stays unchanged`);
}

function assertEffective(book, label, edited = true) {
  const [a, b, c, d] = values(book);
  assert.deepEqual([a.value, b.value, c.value, d.value], [1, 2, 3, 4], `${label}: values`);
  assert.equal(a.fill.type, 'gradient', `${label}: A gradient`);
  assert.equal(a.fill.gradient, 'path', `${label}: A path`);
  assert.equal(a.fill.center.left, edited ? 0.75 : 0.25, `${label}: A center`);
  assert.equal(a.fill.stops.length, edited ? 3 : 2, `${label}: A stops`);
  assert.equal(a.fill.stops[0].position, edited ? 0.1 : 0, `${label}: A first stop`);
  for (const cell of [a, b, c, d]) {
    const positions = [edited && cell !== d ? 0.1 : 0, 1];
    const colors = ['FF112233', 'FF445566'];
    if (edited && (cell === a || cell === b)) {
      positions.splice(1, 0, 0.5);
      colors.splice(1, 0, 'FF778899');
    }
    assert.deepEqual(
      cell.fill.stops.map((stop) => stop.position),
      positions,
      label,
    );
    assert.deepEqual(
      cell.fill.stops.map((stop) => stop.color.argb),
      colors,
      label,
    );
  }
  assert.equal(b.fill.gradient, 'angle', `${label}: B angle`);
  assert.equal(b.fill.degree, 40, `${label}: B degree`);
  assert.equal(b.fill.stops.length, edited ? 3 : 2, `${label}: B effective stops`);
  assert.equal(c.fill.gradient, 'path', `${label}: C path`);
  assert.equal(c.fill.center.left, edited ? 0.75 : 0.25, `${label}: C center`);
  assert.equal(c.fill.stops.length, 2, `${label}: C stops`);
  assert.equal(c.fill.stops[0].position, edited ? 0.1 : 0, `${label}: C first stop`);
  assert.equal(d.fill.gradient, 'path', `${label}: D path`);
  assert.equal(d.fill.center.left, 0.25, `${label}: D center remains original`);
  assert.equal(d.fill.stops.length, 2, `${label}: D stop count remains original`);
  assert.equal(d.fill.stops[0].position, 0, `${label}: D first stop remains original`);
}

let transfers = 0;
let links = 0;
let pairs = 0;
for (const kind of ['row', 'worksheet', 'workbook']) {
  for (const [name, Library] of libraries) {
    const source = setup(Library);
    const copy = transfer(source, kind);
    editAndCheck(copy, `${kind} ${name}`);
    assertEffective(source, `${kind} ${name} source`, false);
    links += 3;
    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const label = `${kind} ${name} -> ${readerName}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assertEffective(loaded, label);
      const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      assertEffective(again, `${label} second save`);
      pairs++;
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} gradient-sharing model transfers, ${links} shared stop-array, stop and center links, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
