import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const path = 'xl/workbook.xml';
const xml = (bytes) => strFromU8(unzipSync(bytes)[path]);
const element = (bytes) => /<workbookProtection[^>]*\/>/.exec(xml(bytes))?.[0];
const load = (bytes) => new Workbook().xlsx.load(bytes);
function book() {
  const w = new Workbook();
  w.addWorksheet('One').getCell('A1').value = 1;
  w.addWorksheet('Two');
  return w;
}
function patched(bytes, record) {
  const parts = unzipSync(bytes);
  parts[path] = strToU8(strFromU8(parts[path]).replace(/<bookViews>|<sheets>/, record + '$&'));
  return zipSync(parts);
}
function expectedHash(password, saltValue, spins) {
  let hash = createHash('sha512')
    .update(Buffer.from(saltValue, 'base64'))
    .update(password, 'utf16le')
    .digest();
  for (let i = 0; i < spins; i++) {
    const round = Buffer.alloc(4);
    round.writeUInt32LE(i);
    hash = createHash('sha512').update(hash).update(round).digest();
  }
  return hash.toString('base64');
}

test('an unprotected workbook has no record and writes no element', async () => {
  const w = book();
  assert.equal(w.workbookProtection, undefined);
  assert.equal('workbookProtection' in w.model, false);
  assert.equal(element(await w.xlsx.writeBuffer()), undefined);
});

test('protection without a password locks the structure before the book views', async () => {
  const w = book();
  w.views = [{}];
  w.properties.date1904 = true;
  await w.protect();
  assert.deepEqual(w.workbookProtection, { lockStructure: true, lockWindows: false });
  const bytes = await w.xlsx.writeBuffer();
  assert.match(
    xml(bytes),
    /<workbookPr date1904="1"\/><workbookProtection lockStructure="1" lockWindows="0"\/><bookViews>/,
  );
  const copy = await load(bytes);
  assert.deepEqual(copy.workbookProtection, w.workbookProtection);
  copy.unprotect();
  assert.equal(copy.workbookProtection, undefined);
  assert.equal(element(await copy.xlsx.writeBuffer()), undefined);
});

test('a password stores the OOXML SHA-512 verifier with a fresh salt', async () => {
  const w = book();
  const password = 'Sample 李🌱';
  await w.protect(password, { spinCount: 3, lockWindows: true });
  const record = w.workbookProtection;
  assert.equal(record.lockStructure, true);
  assert.equal(record.lockWindows, true);
  assert.equal(record.workbookAlgorithmName, 'SHA-512');
  assert.equal(record.workbookSpinCount, 3);
  assert.equal(Buffer.from(record.workbookSaltValue, 'base64').length, 16);
  assert.equal(record.workbookHashValue, expectedHash(password, record.workbookSaltValue, 3));
  const bytes = await w.xlsx.writeBuffer();
  assert.ok(!xml(bytes).includes(password));
  assert.deepEqual((await load(bytes)).workbookProtection, record);
  await w.protect(password, { spinCount: 3 });
  assert.notEqual(w.workbookProtection.workbookSaltValue, record.workbookSaltValue);
  await w.protect('x', { lockStructure: false, spinCount: 2.4 });
  assert.equal(w.workbookProtection.lockStructure, false);
  assert.equal(w.workbookProtection.workbookSpinCount, 2);
});

test('writers wait for a password that is still hashing', async () => {
  const w = book();
  const pending = w.protect('secret', { spinCount: 50 });
  const bytes = await w.xlsx.writeBuffer();
  await pending;
  assert.match(element(bytes), /workbookHashValue=/);
});

test('a later request wins and unprotect cancels pending work', async () => {
  const w = book();
  const first = w.protect('one', { spinCount: 50 });
  await w.protect('two', { spinCount: 1, lockWindows: true });
  await first;
  assert.equal(w.workbookProtection.workbookSpinCount, 1);
  const second = w.protect('three', { spinCount: 50 });
  w.unprotect();
  await second;
  assert.equal(w.workbookProtection, undefined);
});

test('invalid input rejects and leaves the workbook as it was', async () => {
  const w = book();
  await w.protect(null, null);
  const before = w.workbookProtection;
  await assert.rejects(w.protect(5), TypeError);
  await assert.rejects(w.protect('a', { lockWindows: 'yes' }), TypeError);
  await assert.rejects(w.protect('a', { spinCount: 1e8 }), RangeError);
  for (const value of [
    { lockStructure: 'yes' },
    { workbookPassword: 'zzzz' },
    { workbookAlgorithmName: 'SHA-512' },
    { revisionsHashValue: 'AAAA' },
    { workbookSpinCount: -1 },
    'secret',
  ])
    assert.throws(() => (w.workbookProtection = value), /Invalid|Expected/);
  assert.equal(w.workbookProtection, before);
  w.workbookProtection = null;
  assert.equal(w.workbookProtection, undefined);
});

const sha = (size) => Buffer.alloc(size, 7).toString('base64');
const full = {
  lockStructure: true,
  lockWindows: false,
  lockRevision: true,
  workbookAlgorithmName: 'SHA-512',
  workbookHashValue: sha(64),
  workbookSaltValue: sha(16),
  workbookSpinCount: 100000,
  revisionsAlgorithmName: 'SHA-1',
  revisionsHashValue: sha(20),
  revisionsSaltValue: sha(16),
  revisionsSpinCount: 7,
};
const legacy = { lockStructure: true, workbookPassword: 'CF7A', revisionsPassword: '1a2b' };
const attributes = (record) =>
  Object.entries(record)
    .map(([key, value]) => `${key}="${typeof value === 'boolean' ? +value : value}"`)
    .join(' ');

test('revision settings and legacy verifiers survive load, save and model copies', async () => {
  const plain = await book().xlsx.writeBuffer();
  for (const record of [full, legacy]) {
    const w = await load(patched(plain, `<workbookProtection ${attributes(record)}/>`));
    assert.deepEqual(w.workbookProtection, record);
    assert.deepEqual((await load(await w.xlsx.writeBuffer())).workbookProtection, record);
    const copy = new Workbook();
    copy.model = w.model;
    assert.deepEqual(copy.workbookProtection, record);
    const assigned = new Workbook();
    assigned.workbookProtection = w.workbookProtection;
    assert.deepEqual(assigned.workbookProtection, record);
    copy.model = book().model;
    assert.equal(copy.workbookProtection, undefined);
  }
});

test('loading drops malformed values and keeps the rest', async () => {
  const plain = await book().xlsx.writeBuffer();
  const bytes = patched(
    plain,
    '<workbookProtection lockStructure="1" lockWindows="maybe" workbookPassword="12345" ' +
      'revisionsAlgorithmName="SHA-512" revisionsHashValue="!!" revisionsSaltValue="AA==" ' +
      'revisionsSpinCount="1" workbookSpinCount="x"/>',
  );
  const w = await load(bytes);
  assert.deepEqual(w.workbookProtection, { lockStructure: true, revisionsSpinCount: 1 });
  assert.equal((await load(patched(plain, '<workbookProtection/>'))).workbookProtection, undefined);
  await w.xlsx.writeBuffer();
});

test('the streaming writer stores the protection and waits for the hash', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  writer.addWorksheet('Sheet').addRow([1]).commit();
  const pending = writer.protect('secret', { spinCount: 50 });
  const chunks = [];
  writer.stream.on('data', (chunk) => chunks.push(chunk));
  await writer.commit();
  await pending;
  const copy = await load(Buffer.concat(chunks));
  assert.equal(copy.workbookProtection.workbookSpinCount, 50);
  assert.equal(copy.workbookProtection.lockStructure, true);
});
