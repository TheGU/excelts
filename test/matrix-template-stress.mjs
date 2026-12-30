// Run after building with node --max-old-space-size=96 test/matrix-template-stress.mjs.
// A small, eager grid serves as an independent oracle for sparse template edits.
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

let state = 271828;
function next(n) {
  state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
  return Math.floor((state / 4294967296) * n);
}

// At most 200 inserted columns plus the initial 17 in any run.
const stride = 1000;
const key = (row, col) => row * stride + col;
function shift(points, rows, start, removed, inserted) {
  const shifted = new Map();
  for (const [position, id] of points) {
    const index = rows ? Math.floor(position / stride) : position % stride;
    if (index < start) shifted.set(position, id);
    else if (index >= start + removed) {
      shifted.set(position + (inserted - removed) * (rows ? stride : 1), id);
    }
  }
  return shifted;
}

let checks = 0;
for (let run = 0; run < 75; run++) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  const matrix = names.getMatrix('Area');
  let expected = new Map();
  for (let step = 0; step < 100; step++) {
    matrix.template = { tag: { id: step } };
    const operation = next(7);
    const top = 1 + next(12),
      left = 1 + next(12);
    const bottom = top + next(6),
      right = left + next(6);
    const rect = { sheetName: 'Data', top, left, bottom, right };
    if (operation <= 3) {
      if (operation === 0) names.removeEx(rect, 'Area');
      else if (operation === 1) matrix.addCellEx(rect);
      else names.addEx(rect, 'Area');
      for (let row = top; row <= bottom; row++) {
        for (let col = left; col <= right; col++) {
          const position = key(row, col);
          if (operation === 0) expected.delete(position);
          else if (!expected.has(position))
            expected.set(position, operation === 1 ? undefined : step);
        }
      }
    } else if (operation <= 5) {
      const rows = operation === 4;
      const start = top,
        removed = next(3),
        inserted = next(3);
      if (rows) names.spliceRows('Data', start, removed, inserted);
      else names.spliceColumns('Data', start, removed, inserted);
      expected = shift(expected, rows, start, removed, inserted);
    } else {
      const point = matrix.findCellAt('Data', top, left);
      const position = key(top, left);
      assert.equal(point?.tag?.id, expected.get(position));
      if (point?.tag) {
        point.tag.id = -step;
        expected.set(position, -step);
      }
    }
    // Leave most points unread while several additions and splices accumulate.
    if (step % 20 === 19) {
      const observed = new Map(matrix.map((p) => [key(p.row, p.col), p.tag?.id]));
      assert.deepEqual(observed, expected, 'run ' + run + ' step ' + step);
      checks += observed.size;
    }
  }
  assert.equal(sheet.rowCount, 0);
}
console.log('Matched 7500 seeded operations and', checks, 'named point checks on 75 workbooks');
