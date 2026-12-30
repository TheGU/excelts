import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';
import { RangeIndex, visitedRanges } from '../lib/core/range-index.js';

// A fixed seed gives every run the same rectangles.
function randomizer(seed) {
  return (limit) => {
    seed = (seed * 48271) % 2147483647;
    return seed % limit;
  };
}

const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
const name = ({ top, left, bottom, right }) =>
  `${letters[left - 1]}${top}:${letters[right - 1]}${bottom}`;
const meets = (a, b) =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

function rectangle(random) {
  // Most are small. Some span many rows, up to the last one of a sheet.
  const height = [1, 2, 3, 9, 700, 1048576][random(20) === 0 ? 3 + random(3) : random(3)];
  const top = 1 + random(height === 1048576 ? 1 : 1000);
  const left = 1 + random(24);
  return {
    top,
    left,
    bottom: Math.min(1048576, top + height - 1),
    right: left + (height > 9 ? 0 : random(3)),
  };
}

test('merges find their neighbours the way a scan of every merge does', () => {
  const random = randomizer(7);
  const sheet = new Workbook().addWorksheet();
  let merged = [];
  const counts = { added: 0, refused: 0, released: 0 };
  for (let step = 0; step < 3000; step++) {
    const area = rectangle(random);
    if (area.top === area.bottom && area.left === area.right) area.right++;
    const met = merged.filter((other) => meets(other, area));
    if (step % 5 === 4) {
      sheet.unMergeCells(name(area));
      merged = merged.filter((other) => !met.includes(other));
      counts.released += met.length;
    } else if (met.length) {
      assert.throws(() => sheet.mergeCells(name(area)), /already merged/);
      counts.refused++;
    } else {
      sheet.mergeCells(name(area));
      merged.push(area);
      counts.added++;
    }
  }
  assert.ok(Object.values(counts).every((count) => count > 100));
  assert.deepEqual([...sheet.model.merges].sort(), merged.map(name).sort());
  for (let row = 1; row <= 1010; row += 7)
    for (let col = 1; col <= 26; col++) {
      const at = { top: row, left: col, bottom: row, right: col };
      const [area] = merged.filter((other) => meets(other, at));
      const cell = sheet.getCell(row, col);
      assert.equal(cell.isMerged, Boolean(area));
      if (area) assert.equal(cell.master.address, letters[area.left - 1] + area.top);
    }
});

test('validation rules replace the same cells as a grid of single cells', () => {
  const random = randomizer(11);
  const sheet = new Workbook().addWorksheet();
  const grid = new Map();
  for (let step = 1; step <= 600; step++) {
    const area = rectangle(random);
    area.top = 1 + (area.top % 60);
    area.bottom = Math.min(80, Math.max(area.top, area.bottom));
    const rule = { type: 'whole', operator: 'equal', formulae: [step] };
    sheet.dataValidations.add(name(area), rule);
    for (let row = area.top; row <= area.bottom; row++)
      for (let col = area.left; col <= area.right; col++) grid.set(letters[col - 1] + row, step);
  }
  for (let row = 1; row <= 80; row++)
    for (const letter of letters)
      assert.equal(
        sheet.dataValidations.find(letter + row)?.formulae[0],
        grid.get(letter + row),
        letter + row,
      );
});

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const list = (count, item) => Array.from({ length: count }, (_, i) => item(i + 1)).join('');
const column = (n) =>
  (n > 26 ? column(Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + ((n - 1) % 26));

async function load(files, limits) {
  const book = new Workbook();
  book.addWorksheet('Data').getCell('A1').value = 1;
  const parts = unzipSync(await book.xlsx.writeBuffer());
  for (const [name, edit] of Object.entries(files))
    parts[name] = strToU8(edit(new TextDecoder().decode(parts[name])));
  const before = visitedRanges();
  const copy = await new Workbook().xlsx.load(zipSync(parts), { limits });
  return { book: copy, sheet: copy.worksheets[0], visits: visitedRanges() - before };
}
const sheetWith = (xml) => ({
  'xl/worksheets/sheet1.xml': () => `<worksheet xmlns="${main}"><sheetData/>${xml}</worksheet>`,
});

test('an index finds the same rectangles as a complete scan', () => {
  const random = randomizer(13);
  const pick = (low, high) => low + random(high - low + 1);
  const area = (rows, columns) => {
    const top = pick(1, rows);
    const left = pick(1, columns);
    // Mix single rows with rectangles of any height up to the last row.
    const bottom = pick(0, 2) ? Math.min(rows, top + pick(0, 3)) : pick(top, rows);
    return { top, left, bottom, right: Math.min(columns, left + pick(0, 3)) };
  };
  for (const rows of [6, 40, 1_048_576])
    for (let round = 0; round < 60; round++) {
      const index = new RangeIndex();
      let all = [];
      for (let step = 0; step < 80; step++) {
        const next = area(rows, 12);
        const expected = all
          .filter((range) => meets(range, next))
          .sort((a, b) => a.top - b.top || a.left - b.left);
        assert.deepEqual(index.find(next), expected);
        for (const range of expected) index.delete(range);
        all = all.filter((range) => !expected.includes(range));
        index.add(next);
        all.push(next);
      }
      index.clear();
      assert.deepEqual(index.find({ top: 1, left: 1, bottom: rows, right: 12 }), []);
    }
});

test('many tall merges and nested rules load without visiting each other', async () => {
  const merges = await load(
    sheetWith(
      `<mergeCells>${list(4000, (n) => `<mergeCell ref="${column(n)}1:${column(n)}50000"/>`)}</mergeCells>`,
    ),
  );
  assert.equal(merges.sheet.model.merges.length, 4000);
  assert.ok(merges.visits < 4000 * 10, `${merges.visits} visits for merges`);
  const rules = await load(
    sheetWith(
      `<dataValidations>${list(4000, (n) => `<dataValidation type="whole" sqref="A${n}:Z1000000"><formula1>${n}</formula1></dataValidation>`)}</dataValidations>`,
    ),
  );
  assert.deepEqual(rules.sheet.dataValidations.find('Z3999').formulae, [3999]);
  assert.deepEqual(rules.sheet.dataValidations.find('A999999').formulae, [4000]);
  assert.ok(rules.visits < 4000 * 10, `${rules.visits} visits for rules`);
});

test('areas that share rows but no column count toward the element limit', async () => {
  const cells = Array.from({ length: 600 }, (_, i) => 'A' + (2 * i + 1)).join(' ');
  const rule = (ref) =>
    `<dataValidation type="whole" sqref="${ref}"><formula1>1</formula1></dataValidation>`;
  const files = sheetWith(
    `<dataValidations>${rule(cells)}${list(600, (n) => rule(`C${n}:D1048576`))}</dataValidations>`,
  );
  const { sheet } = await load(files);
  assert.equal(sheet.dataValidations.find('D600').type, 'whole');
  await assert.rejects(load(files, { maxElements: 3000 }), { code: 'LIMIT', limit: 'maxElements' });
});

test('tall merges over many rows count toward the element limit', async () => {
  const files = {
    'xl/worksheets/sheet1.xml': () =>
      `<worksheet xmlns="${main}"><sheetData>${list(500, (n) => `<row r="${n}"><c r="A${n}"><v>1</v></c></row>`)}</sheetData>` +
      `<mergeCells>${list(100, (n) => `<mergeCell ref="${column(n + 1)}1:${column(n + 1)}1048576"/>`)}</mergeCells></worksheet>`,
  };
  const { sheet } = await load(files);
  assert.equal(sheet.getCell('C500').master.address, 'C1');
  await assert.rejects(load(files, { maxElements: 5000 }), { code: 'LIMIT', limit: 'maxElements' });
});

test('merges that take large shared formulas apart count toward the element limit', async () => {
  // Every row starts a group that reaches the last row, and a merge covers its master.
  const files = {
    'xl/worksheets/sheet1.xml': () =>
      `<worksheet xmlns="${main}"><sheetData>${list(300, (n) => `<row r="${n}"><c r="A${n}"><v>1</v></c><c r="B${n}"><f t="shared" si="${n}" ref="B${n}:F300">A1</f><v>1</v></c></row>`)}</sheetData>` +
      `<mergeCells>${list(300, (n) => `<mergeCell ref="A${n}:B${n}"/>`)}</mergeCells></worksheet>`,
  };
  const { sheet } = await load(files);
  assert.equal(sheet.model.merges.length, 300);
  await assert.rejects(load(files, { maxElements: 8000 }), { code: 'LIMIT', limit: 'maxElements' });
});

test('many records of one name join, and one that overlaps them is left out', async () => {
  const name = (...refs) =>
    `<definedName name="Parts">${refs.map((ref) => 'Data!$A$' + ref).join(',')}</definedName>`;
  const names = [
    // The second area of the second record repeats a row of the first.
    ...[[11], [21, 11], [21], [31, 41, 31], [31]].map((refs) => name(...refs)),
    list(2000, (n) => name(10_000 - 2 * n)),
  ].join('');
  const { book, visits } = await load({
    'xl/workbook.xml': (xml) =>
      xml.replace('</sheets>', `</sheets><definedNames>${names}</definedNames>`),
  });
  const [{ ranges }] = book.definedNames.model;
  assert.equal(ranges.length, 2003);
  for (const ref of ['Data!$A$11', 'Data!$A$21', 'Data!$A$31', 'Data!$A$6000'])
    assert.ok(ranges.includes(ref), ref);
  assert.ok(!ranges.includes('Data!$A$41'));
  assert.ok(visits < 2000 * 10, `${visits} visits`);
});
