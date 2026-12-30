#!/usr/bin/env node
// Compare shared nested style records across structured model transfers.
// Usage: node test/compare-model-subfields.mjs /tmp/excelts-reference [--reference]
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
  const sharedColor = { argb: 'FF112233' };
  const sharedEdge = { style: 'thin', color: sharedColor };
  sheet.getCell('A1').value = 1;
  sheet.getCell('B1').value = 2;
  sheet.getCell('C1').value = 3;
  sheet.getCell('A1').style = {
    font: { bold: true, color: sharedColor },
    border: { left: sharedEdge },
  };
  sheet.getCell('B1').style = {
    font: { italic: true, color: sharedColor },
    border: { right: sharedEdge },
  };
  sheet.getCell('C1').style = {
    fill: { type: 'pattern', pattern: 'solid', fgColor: sharedColor },
  };
  return book;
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
    kind + ' snapshot',
  );
  const result = new book.constructor();
  if (kind === 'workbook') result.model = model;
  else {
    result.addWorksheet('One');
    if (kind === 'worksheet') result.getWorksheet('One').model = model;
    else result.getWorksheet('One').getRow(1).model = model;
  }
  return result;
}

function styles(book) {
  const sheet = book.getWorksheet('One');
  return ['A1', 'B1', 'C1'].map((address) => sheet.getCell(address).style);
}

function assertIdentity([a, b, c], label) {
  const color = a.font.color;
  assert.equal(color, a.border.left.color, `${label}: border and font share color`);
  assert.equal(color, b.font.color, `${label}: font colors share identity`);
  assert.equal(color, c.fill.fgColor, `${label}: fill color shares identity`);
  assert.equal(a.border.left, b.border.right, `${label}: border edge shares identity`);
  assert.notEqual(a.font, b.font, `${label}: font records stay distinct`);
  assert.notEqual(a.border, b.border, `${label}: border records stay distinct`);
  assert.notEqual(a, b, `${label}: cell style records stay distinct`);
  return { color, edge: a.border.left };
}

function editAndCheck(book, label) {
  const [a, b, c] = styles(book);
  const captured = assertIdentity([a, b, c], label);
  // Mutate through nested getters only after capturing the intended identities.
  a.font.color.argb = 'FF445566';
  assert.equal(b.font.color.argb, 'FF445566', `${label}: color edit reaches B1 font`);
  assert.equal(c.fill.fgColor.argb, 'FF445566', `${label}: color edit reaches C1 fill`);
  assert.equal(captured.color.argb, 'FF445566', `${label}: captured color record edited`);
  a.border.left.style = 'medium';
  assert.equal(b.border.right.style, 'medium', `${label}: edge edit reaches B1`);
  assert.equal(captured.edge.style, 'medium', `${label}: captured edge record edited`);
}

function assertEffective(book, label) {
  const sheet = book.getWorksheet('One');
  assert.deepEqual(
    ['A1', 'B1', 'C1'].map((address) => sheet.getCell(address).value),
    [1, 2, 3],
    `${label}: values`,
  );
  assert.equal(sheet.getCell('A1').font.bold, true, `${label}: A1 bold`);
  assert.equal(sheet.getCell('B1').font.italic, true, `${label}: B1 italic`);
  assert.equal(sheet.getCell('A1').font.color.argb, 'FF445566', `${label}: A1 color`);
  assert.equal(sheet.getCell('B1').font.color.argb, 'FF445566', `${label}: B1 color`);
  assert.equal(sheet.getCell('C1').fill.type, 'pattern', `${label}: C1 fill type`);
  assert.equal(sheet.getCell('C1').fill.pattern, 'solid', `${label}: C1 fill pattern`);
  assert.equal(sheet.getCell('C1').fill.fgColor.argb, 'FF445566', `${label}: C1 fill color`);
  assert.equal(sheet.getCell('A1').border.left.color.argb, 'FF445566', label);
  assert.equal(sheet.getCell('B1').border.right.color.argb, 'FF445566', label);
  assert.equal(sheet.getCell('A1').border.left.style, 'medium', `${label}: A1 left edge`);
  assert.equal(sheet.getCell('B1').border.right.style, 'medium', `${label}: B1 right edge`);
}

let transfers = 0,
  pairs = 0,
  links = 0;
for (const kind of ['row', 'worksheet', 'workbook']) {
  for (const [name, Library] of libraries) {
    const source = setup(Library);
    const copy = transfer(source, kind);
    links += 2;
    editAndCheck(copy, `${kind} ${name}`);
    assert.equal(
      source.getWorksheet('One').getCell('A1').font.color.argb,
      'FF112233',
      `${kind} ${name}: source color isolated`,
    );
    assert.equal(
      source.getWorksheet('One').getCell('A1').border.left.style,
      'thin',
      `${kind} ${name}: source edge isolated`,
    );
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
  `Verified ${transfers} subfield-sharing model transfers, ${links} shared color and border-edge links, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
