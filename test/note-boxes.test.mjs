import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { farCorner, sheetBoxes } from '../lib/core/anchor.js';

const columns = 16384,
  rows = 1048576;
let seed = 7;
const random = (limit) => {
  seed = (seed * 48271) % 2147483647;
  return seed % limit;
};
// Indexes near both ends of a side of the grid, where the sizes are set.
const near = (limit) => (random(2) ? random(40) : limit - 1 - random(40));

// The plain walk, which steps backwards when the box reaches the end of the sheet.
function walked(sheet, start, width, height, size) {
  const to = farCorner(sheet, start, width, height);
  const from = { ...start };
  for (const [index, offset, limit, length, extent] of [
    ['nativeCol', 'nativeColOff', columns, width, size.width],
    ['nativeRow', 'nativeRowOff', rows, height, size.height],
  ]) {
    let last = limit - 1;
    if (to[index] !== last || to[offset] < extent(last)) continue;
    let rest = length;
    while (last > 0 && extent(last) < rest) rest -= extent(last--);
    from[index] = last;
    from[offset] = Math.max(0, extent(last) - rest);
  }
  return [from, to];
}

test('boxes found by binary search equal the walked ones', () => {
  for (let round = 0; round < 12; round++) {
    const sheet = new Workbook().addWorksheet();
    for (let i = 0; i < 50; i++) {
      const column = sheet.getColumn(near(columns) + 1);
      if (random(3)) column.width = [0, 0.1, 3, 25, 80][random(5)];
      else column.hidden = true;
      const row = sheet.getRow(near(rows) + 1);
      if (random(3)) row.height = [0.5, 1, 15, 60, 400][random(5)];
      else row.hidden = true;
    }
    // Some sheets end in a long hidden or narrow run.
    if (round % 3 === 0)
      for (let i = 0; i < 30; i++) {
        sheet.getRow(rows - i).hidden = true;
        sheet.getColumn(columns - i).hidden = true;
      }
    // What each cell takes on screen, read through a box that starts in it.
    const emu = (value) => Math.round(value * 12700);
    const size = {
      width: (col) => {
        const column = sheet.getColumn(col + 1);
        if (column.hidden) return 0;
        const { width } = column;
        if (width === undefined) return 64 * 9525;
        return width && Math.max(1, Math.trunc(((256 * width + 18) / 256) * 7)) * 9525;
      },
      height: (row) => {
        const found = sheet.findRow(row + 1);
        return found?.hidden ? 0 : Math.max(1, emu(found?.height ?? 15));
      },
    };
    const boxes = sheetBoxes(sheet);
    for (let i = 0; i < 40; i++) {
      // A few starts far from both ends make the running distances long.
      const start = {
        nativeCol: near(columns),
        nativeColOff: random(2) * 57150,
        nativeRow: i === 0 ? random(rows) : near(rows),
        nativeRowOff: random(2) * 133350,
      };
      const width = (1 + random(2000)) * 9525,
        height = (1 + random(2000)) * 9525;
      assert.deepEqual(
        boxes(start, width, height),
        walked(sheet, start, width, height, size),
        JSON.stringify({ round, start, width, height }),
      );
    }
  }
});
