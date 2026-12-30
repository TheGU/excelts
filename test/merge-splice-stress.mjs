// Run after npm run build with node --max-old-space-size=96 test/merge-splice-stress.mjs.
// Use ordinary array splices as an independent model of the surviving axis positions.
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

const blocks = [
  [2, 3],
  [5, 7],
  [9, 12],
];
function check(axis, start, count, added, input) {
  const sheet = new Workbook().addWorksheet('Data');
  const address = (n) => (axis === 'row' ? 'B' + n : String.fromCharCode(64 + n) + '2');
  const range = (a, b) => address(a) + ':' + address(b);
  const positions = Array.from({ length: 12 }, (_, i) => i + 1);
  positions.splice(start - 1, count, ...Array(added).fill(input));
  // A merge spans its first through its last surviving line. One line has no
  // merge left, only the value. New lines in between show the merged value.
  const values = positions.map((n) => (n === input ? input : null));
  const merges = [];
  let covered = false;
  for (const [first, last] of blocks) {
    sheet.getCell(address(first)).value = first;
    sheet.mergeCells(range(first, last));
    // Alternate between allocated and lazy followers.
    if ((start + count + added) % 2) sheet.getCell(address(last));
    const members = positions.flatMap((n, i) => (n >= first && n <= last ? [i + 1] : []));
    if (!members.length) continue;
    const [top, bottom] = [members[0], members.at(-1)];
    covered ||= positions.slice(top - 1, bottom).includes('new');
    values.fill(first, top - 1, bottom);
    if (top !== bottom) merges.push(range(top, bottom));
  }
  function edit() {
    if (axis === 'local') sheet.getRow(2).splice(start, count, ...Array(added).fill(input));
    else
      sheet[axis === 'row' ? 'spliceRows' : 'spliceColumns'](
        start,
        count,
        ...Array.from({ length: added }, () => [undefined, input]),
      );
  }
  if (covered) {
    assert.throws(edit, /merged cells/);
    merges.splice(0, Infinity, ...blocks.map(([a, b]) => range(a, b)));
    values.length = 0;
    for (let n = 1; n <= 12; n++)
      values.push(blocks.find(([first, last]) => first <= n && n <= last)?.[0] ?? null);
  } else edit();
  assert.deepEqual(sheet.model.merges, merges);
  values.forEach((value, i) => assert.equal(sheet.getCell(address(i + 1)).value, value));
  assert.equal(sheet.getCell(address(values.length + 1)).value, null);
  return !covered;
}

let accepted = 0;
let rejected = 0;
for (const axis of ['row', 'column', 'local'])
  for (let start = 1; start <= 12; start++)
    for (let count = 0; count <= 10; count++)
      for (let added = 0; added <= 4; added++)
        for (const input of [null, 'new']) {
          try {
            if (check(axis, start, count, added, input)) accepted++;
            else rejected++;
          } catch (cause) {
            throw new Error(JSON.stringify({ axis, start, count, added, input }), { cause });
          }
        }
console.log('Verified', accepted, 'edits and', rejected, 'values rejected inside merges');
