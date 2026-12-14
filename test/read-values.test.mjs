import assert from 'node:assert/strict';
import test from 'node:test';
import { readString, decodeText, readValue } from '../dist/xlsx/reader/values.js';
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
  assert.throws(() => readString(node('si', {}, '', [node('r'), node('r')])));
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
    node('c', {}, '', [node('v', {}, 'NaN')]),
  ])
    assert.throws(() => readValue(n, ['x'], false, false));
});
