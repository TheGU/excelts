import assert from 'node:assert/strict';
import test from 'node:test';
import { readString, decodeText, readValue } from '../lib/xlsx/reader/values.js';
const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const node = (name, attrs = {}, text = '', children = []) => ({
  name,
  uri: ns,
  attrs,
  children,
  text,
});

test('decodes OOXML escapes once and reads simple string items', () => {
  assert.equal(decodeText('_x0041__x005F_x0041_'), 'A_x0041_');
  assert.equal(readString(node('si', {}, '', [node('t', {}, 'hello')])), 'hello');
  assert.equal(readString(node('is', {}, '', [node('t', {}, 'inline')])), 'inline');
  assert.deepEqual(readString(node('si', {}, '', [node('r'), node('r')])), {
    richText: [{ text: '' }, { text: '' }],
  });
});

test('reads shared, inline, boolean and numeric values', () => {
  assert.equal(
    readValue(node('c', { t: 's' }, '', [node('v', {}, '0')]), ['shared'], false, false),
    'shared',
  );
  assert.equal(
    readValue(
      node('c', { t: 'inlineStr' }, '', [node('is', {}, '', [node('t', {}, 'inline')])]),
      [],
      false,
      false,
    ),
    'inline',
  );
  assert.equal(readValue(node('c', { t: 'b' }, '', [node('v', {}, '1')]), [], false, false), true);
  assert.equal(readValue(node('c', {}, '', [node('v', {}, '1.25')]), [], false, false), 1.25);
  assert.equal(readValue(node('c', {}, '', [node('v', {}, '60')]), [], false, true), 60);
});

test('reads dates and cached formula values, rejects invalid data', () => {
  assert.equal(
    readValue(node('c', {}, '', [node('v', {}, '0')]), [], true, true).toISOString(),
    '1904-01-01T00:00:00.000Z',
  );
  assert.equal(
    readValue(
      node('c', { t: 'str' }, '', [node('f', {}, '1+1'), node('v', {}, '2')]),
      [],
      false,
      false,
    ).result,
    '2',
  );
  for (const n of [
    node('c', { t: 'b' }, '', [node('v', {}, '2')]),
    node('c', { t: 's' }, '', [node('v', {}, '3')]),
  ])
    assert.throws(() => readValue(n, ['x'], false, false));
  assert.equal(readValue(node('c', {}, '', [node('v', {}, 'NaN')]), [], false, false), null);
});

const guide = (sb = '0', eb = '2') => node('rPh', { sb, eb }, '', [node('t', {}, 'とうきょう')]);
const properties = node('phoneticPr', { fontId: '0' });
const base = node('t', {}, '東京');

test('phonetic guides follow the base text and never become part of it', () => {
  for (const kind of ['si', 'is']) {
    const read = (...parts) => readString(node(kind, {}, '', parts));
    assert.equal(read(base, properties), '東京');
    assert.equal(read(base, guide()), '東京');
    assert.equal(read(base, guide('0', '1'), guide('1', '2'), properties), '東京');
    const first = node('r', {}, '', [node('t', {}, '_x6771_')]);
    const second = node('r', {}, '', [node('t', {}, '京')]);
    assert.deepEqual(read(first, second, guide(), properties), {
      richText: [{ text: '東' }, { text: '京' }],
    });
  }
});

test('phonetic guides and unrelated content never become part of the text', () => {
  const read = (parts) => readString(node('si', {}, '', parts));
  for (const parts of [[guide()], [properties]]) assert.equal(read(parts), '');
  for (const run of [[base, guide()], [node('t', {}, '東京', [guide()])]])
    assert.deepEqual(read([node('r', {}, '', run)]), { richText: [{ text: '東京' }] });
  for (const parts of [
    [guide(), base],
    [base, properties, guide()],
    [base, properties, properties],
    [base, guide(), base],
    [base, node('other')],
    [base, { ...guide(), uri: 'urn:other' }],
    [base, { ...properties, uri: 'urn:other' }],
    [base, { ...guide(), children: [] }],
    [base, { ...guide(), children: [base, base] }],
    [base, { ...guide(), children: [{ ...base, uri: 'urn:other' }] }],
    [base, { ...guide(), children: [node('t', {}, '', [base])] }],
    [base, { ...properties, children: [base] }],
    [base, node('phoneticPr')],
    [base, guide('-1')],
    [base, guide('x')],
    [base, guide('1', '0')],
    [base, guide('0', '4294967296')],
    [base, guide('0', '3')],
    [base, guide(), guide()],
    [base, { ...guide(), attrs: {} }],
  ])
    assert.equal(read(parts), '東京');
});
