import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

const xml = '<row r="2"><c r="B2" t="inlineStr"><is><t>李 &amp; Ada 🌱</t></is></c></row>';
const bytes = Buffer.from(xml);
function start() {
  const writer = new stream.xlsx.WorkbookWriter({ useSharedStrings: true });
  const sheet = writer.addWorksheet('Rows');
  sheet.addRow(['First']).commit();
  const events = [];
  for (const event of ['zipped', 'finish']) sheet.stream.on(event, () => events.push(event));
  return { writer, sheet, input: sheet.stream, events };
}
async function finish({ writer, events }) {
  await writer.commit();
  assert.deepEqual(events, ['zipped', 'finish']);
  const sheet = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet('Rows');
  assert.equal(sheet.getCell('A1').value, 'First');
  assert.equal(sheet.getCell('B2').value, '李 & Ada 🌱');
  return sheet;
}

test('each string write is encoded independently while the XML decoder spans byte boundaries', async () => {
  const state = start();
  const { input, sheet } = state;
  const cut = bytes.indexOf('李') + 1;
  const next = bytes.indexOf('🌱') + 2;
  assert.equal(await input.write(bytes.subarray(0, cut).toString('base64'), 'BASE64'), true);
  assert.equal(sheet.rowCount, 1);
  assert.equal(
    await input.write(bytes.subarray(cut, next).toString('hex').toUpperCase(), 'hex'),
    true,
  );
  assert.equal(sheet.rowCount, 1);
  input.end(bytes.subarray(next).toString('base64url'), 'base64url');
  assert.equal(sheet.rowCount, 2);
  await finish(state);
});

test('Base64 accepts line breaks, optional padding and the URL-safe alphabet', async () => {
  for (const value of [
    bytes.toString('base64').replace(/.{8}/g, '$& \t\r\n'),
    bytes.toString('base64').replace(/=+$/, ''),
    bytes.toString('base64url'),
  ]) {
    const state = start();
    await state.input.write(value, 'base64');
    await finish(state);
  }
});

test('byte chunks remain raw when an encoding is supplied and can alternate with encoded text', async () => {
  const state = start();
  const cut = bytes.indexOf('李') + 1;
  const tail = new Uint8Array(bytes.subarray(cut + 1));
  await state.input.write(bytes.subarray(0, cut), 'hex');
  await state.input.write(bytes.subarray(cut, cut + 1).toString('latin1'), 'binary');
  await state.input.write(tail.buffer, 'base64');
  state.sheet.addRow([3]).commit();
  const sheet = await finish(state);
  assert.equal(sheet.getCell('A3').value, 3);
});

test('malformed labels and encodings reject instead of silently truncating a valid row', async () => {
  const hex = bytes.toString('hex');
  const base64 = bytes.toString('base64');
  for (const [data, label] of [
    [xml, 'not-an-encoding'],
    [xml, 123],
    [xml, null],
    [hex + '0', 'hex'],
    [hex + 'zz', 'hex'],
    ['ab zz', 'hex'],
    [base64 + '!', 'base64'],
    ['A', 'base64'],
    ['=ABC', 'base64'],
    ['A==', 'base64url'],
    ['AA=A', 'base64'],
    ['AAA===', 'base64url'],
    ['AB==junk', 'base64'],
    [xml, 'ascii'],
    [xml, 'latin1'],
    [xml, 'binary'],
  ]) {
    const { writer, input, events, sheet } = start();
    await assert.rejects(input.write(data, label), TypeError);
    await assert.rejects(writer.commit(), TypeError);
    assert.equal(writer.zip.pointer(), 0);
    assert.deepEqual(events, []);
    assert.equal(sheet.committed, false);
    await assert.rejects(input.write(xml), /closed/);
  }
});

test('a malformed final encoding aborts even after an earlier row was committed', async () => {
  const { writer, input, events } = start();
  await input.write(xml, 'utf-8');
  assert.throws(() => input.end('003', 'hex'), TypeError);
  await assert.rejects(writer.commit(), TypeError);
  assert.equal(writer.zip.pointer(), 0);
  assert.deepEqual(events, []);
});

test('decoded bytes still obey UTF-8, XML and cumulative fragment limits', async () => {
  for (const [first, second, code] of [
    [Buffer.from([0xe6]), Buffer.from([0xff]), 'XML'],
    [
      Buffer.from('<row r="2" a="' + 'a'.repeat(40000)),
      Buffer.from('" b="' + 'b'.repeat(30000) + '"/>'),
      'LIMIT',
    ],
    [Buffer.from('<row r="2">'), Buffer.from('<drawing/></row>'), 'UNSUPPORTED'],
  ]) {
    const { writer, input } = start();
    await input.write(first.toString('base64'), 'base64');
    await assert.rejects(input.write(second.toString('hex'), 'hex'), { code });
    await assert.rejects(writer.commit(), { code });
    assert.equal(writer.zip.pointer(), 0);
  }
});

test('oversized text is rejected before encoded bytes reach the XML reader', async () => {
  const max = 64 * 1024 * 1024;
  for (const [unit, encoding, count] of [
    ['00', 'hex', max + 1],
    ['李', 'utf8', Math.ceil(max / 3)],
    ['A', 'base64', Math.ceil(max / 3) * 4],
  ]) {
    const { writer, input } = start();
    const failure = { code: 'LIMIT', limit: 'maxInputBytes' };
    await assert.rejects(input.write(unit.repeat(count), encoding), failure);
    await assert.rejects(writer.commit(), failure);
    assert.equal(writer.zip.pointer(), 0);
  }
});

test('encoded transport size and decoded XML size have independent limits', async () => {
  const state = start();
  const max = 64 * 1024 * 1024;
  await state.input.write(' '.repeat(max) + bytes.toString('base64'), 'base64');
  await finish(state);
  const failed = start();
  const limit = { code: 'LIMIT', limit: 'maxInputBytes' };
  await assert.rejects(failed.input.write(' '.repeat(max * 2 + 1), 'base64'), limit);
  await assert.rejects(failed.writer.commit(), limit);
  assert.equal(failed.writer.zip.pointer(), 0);
});

test('explicit UTF-8 still rejects unpaired surrogates and binary payloads must decode as UTF-8', async () => {
  for (const [data, encoding] of [
    ['\ud800', 'UTF-8'],
    ['ff', 'hex'],
    ['/w==', 'base64'],
    ['\xff', 'binary'],
  ]) {
    const { input, writer } = start();
    await assert.rejects(input.write(data, encoding), { code: 'XML' });
    await assert.rejects(writer.commit(), { code: 'XML' });
    assert.equal(writer.zip.pointer(), 0);
  }
});
