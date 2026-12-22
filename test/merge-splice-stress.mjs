// Run after npm run build with node --max-old-space-size=96 test/merge-splice-stress.mjs.
// Use ordinary array splices as an independent model of the surviving axis positions.
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

const blocks = [
  [2, 3],
  [5, 7],
  [9, 12],
];
function check(axis, start, count, added) {
  const sheet = new Workbook().addWorksheet('Data');
  const address = (n) => (axis === 'row' ? 'B' + n : String.fromCharCode(64 + n) + '2');
  const range = (a, b) => address(a) + ':' + address(b);
  const positions = Array.from({ length: 12 }, (_, i) => i + 1);
  positions.splice(start - 1, count, ...Array(added).fill(null));
  const expected = [];
  let split = false;
  for (const [first, last] of blocks) {
    sheet.getCell(address(first)).value = first;
    sheet.mergeCells(range(first, last));
    // Alternate between allocated and lazy followers.
    if ((start + count + added) % 2) sheet.getCell(address(last));
    const members = positions.flatMap((n, i) => (n >= first && n <= last ? [i + 1] : []));
    if (!members.length) continue;
    if (members.length !== last - first + 1 || members.at(-1) - members[0] !== last - first)
      split = true;
    expected.push({ ref: range(members[0], members.at(-1)), members, first });
  }
  function edit() {
    if (axis === 'local') sheet.getRow(2).splice(start, count, ...Array(added).fill(null));
    else
      sheet[axis === 'row' ? 'spliceRows' : 'spliceColumns'](
        start,
        count,
        ...Array.from({ length: added }, () => []),
      );
  }
  if (split) {
    assert.throws(edit, /merge/i);
    assert.deepEqual(
      sheet.model.merges,
      blocks.map(([a, b]) => range(a, b)),
    );
    for (const [first, last] of blocks) assert.equal(sheet.getCell(address(last)).value, first);
    return false;
  }
  edit();
  assert.deepEqual(
    sheet.model.merges,
    expected.map((e) => e.ref),
  );
  for (const { members, first } of expected)
    for (const n of members) assert.equal(sheet.getCell(address(n)).value, first);
  return true;
}

let accepted = 0;
let rejected = 0;
for (const axis of ['row', 'column', 'local'])
  for (let start = 1; start <= 12; start++)
    for (let count = 0; count <= 10; count++)
      for (let added = 0; added <= 4; added++) {
        try {
          if (check(axis, start, count, added)) accepted++;
          else rejected++;
        } catch (cause) {
          throw new Error(JSON.stringify({ axis, start, count, added }), { cause });
        }
      }
console.log('Verified', accepted, 'edits and', rejected, 'rejected splits');
