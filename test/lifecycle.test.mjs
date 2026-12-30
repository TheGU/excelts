import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

test('direct cell merge shares master value and style and unmerge releases it', () => {
  const sheet = new Workbook().addWorksheet();
  const master = sheet.getCell('A1');
  const follower = sheet.getCell('B1');
  master.value = 'master';
  master.font = { bold: true };

  follower.merge(master);
  assert.equal(master.isMerged, true);
  assert.equal(follower.isMerged, true);
  assert.equal(follower.value, master.value);
  assert.equal(follower.font.bold, true);
  assert.equal(sheet.hasMerges, false);

  follower.unmerge();
  assert.equal(follower.value, null);
  assert.equal(master.isMerged, false);
});

test('ignoreStyle preserves follower style when directly merged', () => {
  const sheet = new Workbook().addWorksheet();
  const master = sheet.getCell('A1');
  const follower = sheet.getCell('B1');
  master.font = { bold: true };
  follower.font = { italic: true };
  follower.merge(master, true);
  assert.equal(follower.value, master.value);
  assert.equal(follower.font.italic, true);
  assert.equal(follower.font.bold, undefined);
});

test('direct merge reference counts can be added and released', () => {
  const sheet = new Workbook().addWorksheet();
  const master = sheet.getCell('A1');
  const follower = sheet.getCell('B1');
  master.addMergeRef();
  master.addMergeRef();
  assert.equal(master.isMerged, true);
  master.releaseMergeRef();
  assert.equal(master.isMerged, true);
  master.releaseMergeRef();
  assert.equal(master.isMerged, false);
  follower.merge(master);
  follower.releaseMergeRef();
  assert.equal(master.isMerged, true);
  follower.release();
  assert.equal(master.isMerged, false);
});

test('direct merge rejects self, cross-sheet and cyclic links', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const other = book.addWorksheet();
  const a = sheet.getCell('A1');
  const b = sheet.getCell('B1');
  assert.throws(() => a.merge(a));
  assert.throws(() => a.merge(other.getCell('A1')));
  a.merge(b);
  assert.throws(() => b.merge(a));
});

test('direct links preserve multiple references across model edits and guard structural changes', () => {
  const b = new Workbook(),
    s = b.addWorksheet(),
    a = s.getCell('A1'),
    z = s.getCell('C2'),
    v = s.getCell('E3');
  a.value = 1;
  z.merge(a);
  v.merge(a, true);
  z.value = 3;
  assert.equal(a.value, 3);
  assert.throws(() => s.mergeCells('A1:B1'));
  assert.throws(() => s.spliceRows(2, 1));
  assert.throws(() => {
    s.getRow(1).values = [];
  });
  assert.throws(() => a.destroy());
  const c = new Workbook();
  c.model = b.model;
  assert.equal(c.getWorksheet().getCell('C2').master.address, 'A1');
  z.destroy();
  assert.equal(a.isMerged, true);
  assert.equal(s.findCell('C2'), undefined);
  v.unmerge();
  assert.equal(a.isMerged, false);
});
test('disposal frees allocated handles and preserves the surrounding grid and worksheet merges', async () => {
  const b = new Workbook(),
    s = b.addWorksheet(),
    r = s.addRow([1, 2]),
    a = r.getCell(1);
  r.commit();
  s.commit();
  assert.equal(s.getCell('A1').value, 1);
  a.destroy();
  assert.equal(s.findCell('A1'), undefined);
  assert.equal(r.getCell(1).value, null);
  assert.equal(r.getCell(2).value, 2);
  s.mergeCells('B1:D1');
  assert.throws(() => s.getCell('D1').destroy());
  assert.throws(() => r.destroy());
  s.getCell('D1').unmerge();
  assert.equal(s.hasMerges, false);
  const last = s.addRow(['last']);
  r.destroy();
  assert.equal(s.findRow(1), undefined);
  assert.equal(s.getRow(2), last);
  const copy = await new Workbook().xlsx.load(await b.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('A2').value, 'last');
  last.destroy();
  assert.equal(s.rowCount, 0);
});
