import assert from 'node:assert/strict';
import test from 'node:test';
import { relsPath, resolveTarget } from '../dist/xlsx/reader/paths.js';

test('resolves relative and package absolute relationship targets', () => {
  assert.equal(resolveTarget('', 'xl/workbook.xml'), 'xl/workbook.xml');
  assert.equal(
    resolveTarget('xl/workbook.xml', 'worksheets/sheet1.xml'),
    'xl/worksheets/sheet1.xml',
  );
  assert.equal(resolveTarget('xl/worksheets/sheet1.xml', '../styles.xml'), 'xl/styles.xml');
  assert.equal(resolveTarget('xl/workbook.xml', '/docProps/core.xml'), 'docProps/core.xml');
  assert.equal(resolveTarget('', '/[Content_Types].xml'), '[Content_Types].xml');
});

test('derives relationship part paths', () => {
  assert.equal(relsPath(''), '_rels/.rels');
  assert.equal(relsPath('xl/workbook.xml'), 'xl/_rels/workbook.xml.rels');
  assert.equal(relsPath('xl/worksheets/sheet1.xml'), 'xl/worksheets/_rels/sheet1.xml.rels');
});

test('rejects malformed, external, ambiguous, and escaping targets without echoing input', () => {
  for (const target of [
    'https://example.test/a',
    'file:///tmp/a',
    '//host/a',
    '../../outside',
    'a/%2e%2e/foo',
    '/',
    'a\\b',
    'a?x',
    'a#x',
    'a//b',
    './a',
    'a/',
    'a%2fb',
    'a%5Cb',
    'bad\nname',
  ]) {
    assert.throws(
      () => resolveTarget('xl/workbook.xml', target),
      (error) => {
        assert.equal(error.code, 'PACKAGE');
        assert.equal(error.message.includes(target), false);
        return true;
      },
    );
  }
  assert.throws(() => relsPath('/xl/workbook.xml'), { code: 'PACKAGE' });
});
