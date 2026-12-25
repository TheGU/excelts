import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from 'excelts';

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
