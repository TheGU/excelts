#!/usr/bin/env node
// Compare shared rich-text records across structured model transfers.
// Usage: node test/compare-model-rich-text.mjs /tmp/excelts-reference [--reference]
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
  const font = { bold: true, color: { argb: 'FF112233' } };
  const run = { text: 'Hello', font };
  const runs = [run, { text: '!' }];
  const label = { richText: runs };
  sheet.getCell('A1').value = label;
  sheet.getCell('B1').value = label;
  sheet.getCell('C1').value = { richText: runs };
  sheet.getCell('D1').value = { richText: [run, { text: '?' }] };
  sheet.getCell('E1').value = structuredClone(label);
  sheet.getCell('E1').font = font;
  return book;
}

function cells(book) {
  return ['A1', 'B1', 'C1', 'D1', 'E1'].map((address) => book.getWorksheet('One').getCell(address));
}

function assertIdentity([a, b, c, d, e], label) {
  const ar = a.value.richText;
  const br = b.value.richText;
  const cr = c.value.richText;
  const dr = d.value.richText;
  const er = e.value.richText;
  assert.equal(a.value, b.value, `${label}: A/B labels share identity`);
  assert.equal(ar, br, `${label}: A/B arrays share identity`);
  assert.equal(ar[0], br[0], `${label}: A/B runs share identity`);
  assert.equal(ar[0].font, br[0].font, `${label}: A/B fonts share identity`);
  assert.equal(ar, cr, `${label}: A/C arrays share identity`);
  assert.equal(ar[0], cr[0], `${label}: A/C runs share identity`);
  assert.equal(ar[0].font, cr[0].font, `${label}: A/C fonts share identity`);
  assert.notEqual(a.value, c.value, `${label}: C has its own label`);
  assert.equal(ar[0], dr[0], `${label}: A/D first run shares identity`);
  assert.equal(ar[0].font, dr[0].font, `${label}: A/D first font shares identity`);
  assert.notEqual(ar, dr, `${label}: D has its own array`);
  assert.notEqual(a.value, e.value, `${label}: E label is independent`);
  assert.notEqual(ar, er, `${label}: E array is independent`);
  assert.notEqual(ar[0], er[0], `${label}: E run is independent`);
  assert.notEqual(ar[0].font, er[0].font, label);
  assert.equal(ar[0].font, e.font, `${label}: E cell font links to original run font`);
}

function transfer(book, kind) {
  const sheet = book.getWorksheet('One');
  const model = structuredClone(
    kind === 'workbook' ? book.model : kind === 'worksheet' ? sheet.model : sheet.getRow(1).model,
  );
  const tab = kind === 'workbook' ? model.worksheets[0] : model;
  const row = kind === 'row' ? model : tab.rows[0];
  assertIdentity(
    row.cells.map((cell) => ({ value: cell.value, font: cell.style.font })),
    `${kind} snapshot`,
  );
  const copy = new book.constructor();
  if (kind === 'workbook') copy.model = model;
  else {
    copy.addWorksheet('One');
    if (kind === 'worksheet') copy.getWorksheet('One').model = model;
    else copy.getWorksheet('One').getRow(1).model = model;
  }
  assertIdentity(cells(copy), `${kind} restored`);
  return copy;
}

function richText(cell) {
  return cell.value?.richText?.map((run) => run.text).join('') ?? cell.text;
}

function assertEffective(book, label, edited = true) {
  const [a, b, c, d, e] = cells(book);
  assert.deepEqual(
    [a, b, c, d, e].map(richText),
    edited
      ? ['Bye!~', 'Bye!~', 'Bye!~', 'Bye?', 'Hello!']
      : ['Hello!', 'Hello!', 'Hello!', 'Hello?', 'Hello!'],
    `${label}: rich-text values`,
  );
  for (const cell of [a, b, c, d, e]) {
    const font = cell.value.richText[0].font;
    assert.equal(font.color.argb, 'FF112233', `${label}: run color`);
    assert.equal(font.bold, true, label);
    assert.equal(Boolean(font.italic), edited && cell !== e, label);
  }
  assert.equal(e.font.color.argb, 'FF112233', label);
  assert.equal(Boolean(e.font.italic), edited, `${label}: E linked font italic`);
}

function editAndCheck(book, label) {
  const [a, b, c, d, e] = cells(book);
  a.value.richText[0].text = 'Bye';
  a.value.richText.push({ text: '~' });
  a.value.richText[0].font.italic = true;
  assert.deepEqual(
    [richText(a), richText(b), richText(c), richText(d), richText(e)],
    ['Bye!~', 'Bye!~', 'Bye!~', 'Bye?', 'Hello!'],
    `${label}: edits`,
  );
  assert.equal(e.font.italic, true, `${label}: shared font edit reaches E cell style`);
}

let transfers = 0;
let pairs = 0;
for (const kind of ['row', 'worksheet', 'workbook']) {
  for (const [name, Library] of libraries) {
    const source = setup(Library);
    const copy = transfer(source, kind);
    editAndCheck(copy, `${kind} ${name}`);
    assertEffective(source, `${kind} ${name} source`, false);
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
  `Verified ${transfers} shared rich-text model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
