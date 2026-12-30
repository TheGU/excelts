import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const path = 'xl/worksheets/sheet1.xml';
const xml = (bytes) => strFromU8(unzipSync(bytes)[path]);
const block = (bytes) => /<ignoredErrors>.*<\/ignoredErrors>/.exec(xml(bytes))?.[0];
const load = (bytes, options) => new Workbook().xlsx.load(bytes, options);
const flags = [
  'evalError',
  'twoDigitTextYear',
  'numberStoredAsText',
  'formula',
  'formulaRange',
  'unlockedFormula',
  'emptyCellReference',
  'listDataValidation',
  'calculatedColumn',
];
function book() {
  const w = new Workbook(),
    s = w.addWorksheet('One');
  s.getCell('A2').value = '12';
  return { w, s };
}
function patched(bytes, record) {
  const parts = unzipSync(bytes);
  parts[path] = strToU8(strFromU8(parts[path]).replace('</worksheet>', record + '$&'));
  return zipSync(parts);
}

test('an empty list writes nothing and adds nothing to the model', async () => {
  const { w, s } = book();
  assert.deepEqual(s.ignoredErrors, []);
  assert.equal('ignoredErrors' in s.model, false);
  assert.equal(block(await w.xlsx.writeBuffer()), undefined);
});

test('records are written after the page breaks and before drawings, and load again', async () => {
  const { w, s } = book();
  s.ignoredErrors = [{ ref: 'A2:A500', numberStoredAsText: true }];
  s.ignoredErrors.push({
    ref: 'B1 c3:D4',
    ...Object.fromEntries(flags.map((flag) => [flag, true])),
  });
  s.getRow(2).addPageBreak();
  const id = w.addImage({ extension: 'gif', buffer: new Uint8Array([71, 73, 70]) });
  s.addImage(id, 'B4:D5');
  const bytes = await w.xlsx.writeBuffer();
  assert.equal(
    block(bytes),
    '<ignoredErrors><ignoredError sqref="A2:A500" numberStoredAsText="1"/>' +
      `<ignoredError sqref="B1 C3:D4" ${flags.map((flag) => flag + '="1"').join(' ')}/></ignoredErrors>`,
  );
  assert.match(xml(bytes), /<\/rowBreaks><ignoredErrors>.*<\/ignoredErrors><drawing /);
  const copy = (await load(bytes)).getWorksheet();
  assert.deepEqual(copy.ignoredErrors[0], { ref: 'A2:A500', numberStoredAsText: true });
  assert.deepEqual(Object.keys(copy.ignoredErrors[1]), ['ref', ...flags]);
  copy.ignoredErrors[0].formula = true;
  copy.ignoredErrors.splice(1);
  assert.match(
    block(await copy.workbook.xlsx.writeBuffer()),
    /^<ignoredErrors><ignoredError sqref="A2:A500" numberStoredAsText="1" formula="1"\/><\/ignoredErrors>$/,
  );
});

test('assignment copies the records and rejects invalid ones without a change', () => {
  const { s } = book();
  const source = { ref: 'A1', formula: true, evalError: false, twoDigitTextYear: null };
  s.ignoredErrors = [source];
  const [kept] = s.ignoredErrors;
  assert.notEqual(kept, source);
  assert.deepEqual(kept, { ref: 'A1', formula: true, evalError: false });
  for (const value of [
    [{ ref: 'A1' }],
    [{ ref: 'A1', formula: false }],
    [{ ref: '', formula: true }],
    [{ ref: 'A1,B2', formula: true }],
    [{ ref: 'A0', formula: true }],
    [{ ref: 'A1', formula: 'yes' }],
    [{ formula: true }],
    [null],
    'A1',
  ])
    assert.throws(() => (s.ignoredErrors = value), /Invalid|Expected/);
  assert.deepEqual(s.ignoredErrors, [kept]);
  s.ignoredErrors = null;
  assert.deepEqual(s.ignoredErrors, []);
});

test('a later invalid edit fails the save', async () => {
  const { w, s } = book();
  s.ignoredErrors = [{ ref: 'A1', formula: true }];
  s.ignoredErrors[0].formula = false;
  await assert.rejects(w.xlsx.writeBuffer(), RangeError);
  s.ignoredErrors[0] = { ref: 'nowhere', formula: true };
  await assert.rejects(w.xlsx.writeBuffer(), RangeError);
});

test('worksheet and workbook models carry separate copies', async () => {
  const { w, s } = book();
  s.ignoredErrors = [{ ref: 'A2', numberStoredAsText: true }];
  const copy = new Workbook();
  copy.model = w.model;
  const other = copy.getWorksheet();
  assert.deepEqual(other.ignoredErrors, s.ignoredErrors);
  other.ignoredErrors[0].ref = 'B2';
  assert.equal(s.ignoredErrors[0].ref, 'A2');
  const target = w.addWorksheet('Two');
  target.model = { ...s.model, name: 'Two' };
  assert.deepEqual(target.ignoredErrors, s.ignoredErrors);
  assert.throws(
    () => (target.model = { ...s.model, name: 'Two', ignoredErrors: [{ ref: 'A1' }] }),
    RangeError,
  );
  assert.deepEqual(target.ignoredErrors, s.ignoredErrors);
  const { ignoredErrors, ...plain } = s.model;
  target.model = { ...plain, name: 'Two' };
  assert.deepEqual(target.ignoredErrors, []);
});

test('loading skips bad records, honors the limit and ignoreNodes', async () => {
  const plain = await book().w.xlsx.writeBuffer();
  const bytes = patched(
    plain,
    '<ignoredErrors><ignoredError sqref="A1" formula="1"/><ignoredError sqref="#REF!" formula="1"/>' +
      '<ignoredError formula="1"/><ignoredError sqref="B1" formula="0"/>' +
      '<ignoredError sqref="C1 C2 C3" evalError="true" formula="x"/></ignoredErrors>',
  );
  const sheet = (await load(bytes)).getWorksheet();
  assert.deepEqual(sheet.ignoredErrors, [
    { ref: 'A1', formula: true },
    { ref: 'C1 C2 C3', evalError: true },
  ]);
  await assert.rejects(load(bytes, { limits: { maxIgnoredErrors: 6 } }), {
    code: 'LIMIT',
    limit: 'maxIgnoredErrors',
  });
  await load(bytes, { limits: { maxIgnoredErrors: 7 } });
  const skipped = await load(bytes, {
    ignoreNodes: ['ignoredErrors'],
    limits: { maxIgnoredErrors: 1 },
  });
  assert.deepEqual(skipped.getWorksheet().ignoredErrors, []);
});

test('the streaming writer captures the records at commit', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const chunks = [];
  writer.stream.on('data', (chunk) => chunks.push(chunk));
  const sheet = writer.addWorksheet('Sheet');
  sheet.addRow(['1']);
  sheet.ignoredErrors.push({ ref: 'A1', numberStoredAsText: true });
  sheet.commit();
  sheet.ignoredErrors.push({ ref: 'B1', formula: true });
  await writer.commit();
  const copy = await load(Buffer.concat(chunks));
  assert.deepEqual(copy.getWorksheet().ignoredErrors, [{ ref: 'A1', numberStoredAsText: true }]);
});
