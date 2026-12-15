import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { Workbook } from 'excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const path = 'xl/worksheets/sheet1.xml';
const xml = (bytes) => strFromU8(unzipSync(bytes)[path]);
test('worksheet permissions encode denied actions and preserve unprotected sheets', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const flags = {
    selectLockedCells: false,
    selectUnlockedCells: false,
    objects: false,
    scenarios: false,
    formatCells: true,
    formatRows: true,
    formatColumns: true,
    insertRows: true,
    insertColumns: true,
    insertHyperlinks: true,
    deleteRows: true,
    deleteColumns: true,
    sort: true,
    autoFilter: true,
    pivotTables: true,
  };
  await s.protect('', flags);
  const bytes = await w.xlsx.writeBuffer();
  assert.match(xml(bytes), /<sheetProtection sheet="1"/);
  for (const [key, value] of Object.entries(flags))
    assert.match(xml(bytes), new RegExp(key + '="' + Number(!value) + '"'));
  assert.doesNotMatch(xml(bytes), /hashValue|saltValue|spinCount/);
  const copy = await new Workbook().xlsx.load(bytes);
  const sheet = copy.getWorksheet();
  assert.deepEqual(sheet.sheetProtection, { sheet: true, ...flags });
  sheet.unprotect();
  assert.equal(sheet.sheetProtection, null);
  assert.doesNotMatch(xml(await copy.xlsx.writeBuffer()), /sheetProtection/);
});
test('password protection uses the OOXML UTF-16LE encoding, fresh salt and exact spin count', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const password = 'Sample 李🌱';
  await s.protect(password, { spinCount: 3, sort: true });
  const bytes = await w.xlsx.writeBuffer();
  assert.ok(!xml(bytes).includes(password));
  const original = s.sheetProtection;
  const salt = Buffer.from(original.saltValue, 'base64');
  assert.equal(salt.length, 16);
  let expected = createHash('sha512').update(salt).update(password, 'utf16le').digest();
  for (let i = 0; i < 3; i++) {
    const round = Buffer.alloc(4);
    round.writeUInt32LE(i);
    expected = createHash('sha512').update(expected).update(round).digest();
  }
  assert.equal(original.hashValue, expected.toString('base64'));
  const copy = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(copy.getWorksheet().sheetProtection, original);
  await s.protect(password, { spinCount: 3 });
  assert.notEqual(s.sheetProtection.saltValue, original.saltValue);
});
test('invalid settings preserve the original protection and unprotect cancels a pending operation', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  await s.protect('');
  const initial = s.sheetProtection;
  for (const options of [
    { spinCount: -1 },
    { spinCount: Infinity },
    { spinCount: 1.2 },
    { sort: 1 },
  ]) {
    await assert.rejects(s.protect('sample', options));
    assert.equal(s.sheetProtection, initial);
  }
  const writing = s.protect('synthetic', { spinCount: 10 });
  s.unprotect();
  await writing;
  assert.equal(s.sheetProtection, null);
});
test('import preserves legacy marks without hashing and rejects incomplete modern metadata', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  await s.protect('');
  const parts = unzipSync(await w.xlsx.writeBuffer());
  const original = strFromU8(parts[path]);
  parts[path] = strToU8(original.replace('<sheetProtection ', '<sheetProtection password="BEEF" '));
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.match(xml(await copy.xlsx.writeBuffer()), /password="BEEF"/);
  parts[path] = strToU8(
    original.replace('<sheetProtection ', '<sheetProtection algorithmName="SHA-512" '),
  );
  await assert.rejects(w.xlsx.load(zipSync(parts)));
  assert.equal(w.getWorksheet(), s);
});
