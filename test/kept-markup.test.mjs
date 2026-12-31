import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Budget } from '../lib/xlsx/reader/budget.js';
import { captureXml } from '../lib/xlsx/reader/capture.js';

const encode = (text) => new TextEncoder().encode(text);
const capture = (text, rules = {}, limits = {}) =>
  captureXml(typeof text === 'string' ? encode(text) : text, new Budget({ limits }), rules);
const written = (text, rules) => capture(text, rules).join('');
const rejected = (text, code) =>
  assert.throws(() => capture(text), { name: 'XlsxReadError', code }, text);

test('kept markup is written again with its own prefixes, order and text', () => {
  const source =
    '<?xml version="1.0"?>\r\n<!-- note --><c:root xmlns:c="urn:c" b="2" a="1" xmlns="urn:d">' +
    '<?pi x?><child xml:space="preserve"> one &amp; <![CDATA[<two>]]> </child><c:empty></c:empty>' +
    '<c:value z=\'"\' y="&#10;&#9;&lt;&#x1F600;">_x000D_&#13;\r\n]]&gt;</c:value></c:root>';
  const text = written(source);
  assert.equal(
    text,
    '<c:root xmlns:c="urn:c" b="2" a="1" xmlns="urn:d"><child xml:space="preserve"> one &amp; ' +
      '&lt;two&gt; </child><c:empty/><c:value z="&quot;" y="&#10;&#9;&lt;😀">_x000D_&#13;\n]]&gt;' +
      '</c:value></c:root>',
  );
  assert.equal(written(text), text);
});

test('declarations and markup cannot pass through as text', () => {
  rejected('<!DOCTYPE a><a/>', 'XML');
  rejected('<!DOCTYPE a [<!ENTITY e "x">]><a>&e;</a>', 'XML');
  rejected('<a>&e;</a>', 'XML');
  rejected('<a>&constructor;</a>', 'XML');
  rejected('<a>&#1;</a>', 'XML');
  rejected('<a b="&#xD800;"/>', 'XML');
  rejected('<a>\u0001</a>', 'XML');
  rejected('<a><b></a></b>', 'XML');
  rejected('<a/><b/>', 'XML');
  rejected('<a b="1" b="2"/>', 'XML');
  rejected('<a', 'XML');
  rejected(new Uint8Array([0x3c, 0x61, 0x3e, 0xff, 0x3c, 0x2f, 0x61, 0x3e]), 'XML');
  assert.equal(written('<a>&lt;/a&gt;&lt;b&gt;</a>'), '<a>&lt;/a&gt;&lt;b&gt;</a>');
});

test('odd names and namespace declarations are refused', () => {
  rejected('<p:a/>', 'XML');
  rejected('<a p:b="1"/>', 'XML');
  // Names on Object.prototype are unbound unless explicitly declared.
  rejected('<constructor:a/>', 'XML');
  rejected('<__proto__:a/>', 'XML');
  rejected('<a toString:b="1"/>', 'XML');
  for (const prefix of ['constructor', '__proto__', 'toString']) {
    const bound = `<${prefix}:a xmlns:${prefix}="urn:a"/>`;
    assert.equal(written(bound), bound);
  }
  // The parser splits a name at the first of several colons.
  rejected('<a:b:c xmlns:a="urn:a"/>', 'UNSUPPORTED');
  rejected('<:a/>', 'UNSUPPORTED');
  rejected('<a xmlns:="urn:a"/>', 'UNSUPPORTED');
  rejected('<a xmlns:a:b="urn:a"/>', 'UNSUPPORTED');
  rejected('<é/>', 'UNSUPPORTED');
  rejected('<a xmlns:p=""/>', 'UNSUPPORTED');
  rejected('<a xmlns:p="http://www.w3.org/2000/xmlns/"/>', 'UNSUPPORTED');
  rejected('<a xmlns:p="http://www.w3.org/XML/1998/namespace"/>', 'UNSUPPORTED');
  rejected('<a xmlns:xmlns="http://www.w3.org/2000/xmlns/"/>', 'UNSUPPORTED');
  rejected('<a xmlns:p="urn:a" xmlns:q="urn:a" p:b="1" q:b="2"/>', 'UNSUPPORTED');
  rejected('<a xmlns="http://purl.oclc.org/ooxml/drawingml/main"/>', 'UNSUPPORTED');
  assert.equal(
    written(
      '<a xmlns:xml="http://www.w3.org/XML/1998/namespace" xmlns="" xml:lang="en"><b xmlns="urn:&quot;&lt;"/></a>',
    ),
    '<a xmlns="" xml:lang="en"><b xmlns="urn:&quot;&lt;"/></a>',
  );
});

test('rules leave out or replace attributes and elements', () => {
  const xml = capture(
    '<r xmlns:p="urn:p" p:id="7" gone="1" kept="2"><skip><deep>x</deep></skip><p:at><col>3</col></p:at>end</r>',
    {
      attribute: ({ name, value }) =>
        name === 'p:id'
          ? { slot: 'relationship', attribute: name, id: value }
          : name === 'gone'
            ? null
            : undefined,
      element: ({ name }, parent) =>
        name === 'skip' ? 'omit' : name === 'at' && parent.name === 'r' ? 'replace' : undefined,
      replace: (node, prefix) => ({ prefix, col: node.children[0].text }),
    },
  );
  assert.deepEqual(xml, [
    '<r xmlns:p="urn:p"',
    { slot: 'relationship', attribute: 'p:id', id: '7' },
    ' kept="2">',
    { prefix: 'p', col: '3' },
    'end</r>',
  ]);
  // The replacement has no place for attributes, so a binding on it would be lost.
  assert.throws(
    () =>
      capture('<r><p:at xmlns:p="urn:p"/></r>', {
        element: ({ name }) => (name === 'at' ? 'replace' : undefined),
      }),
    { code: 'UNSUPPORTED' },
  );
});

test('kept markup counts its own size, also when escapes make it grow', () => {
  const long = `<a>${'&gt;'.repeat(50_000)}</a>`;
  assert.equal(written(long), long);
  assert.throws(() => capture(long, {}, { maxKeptBytes: long.length - 1 }), {
    code: 'LIMIT',
    limit: 'maxKeptBytes',
  });
  capture(long, {}, { maxKeptBytes: long.length });
  assert.throws(() => capture('<a><b/></a>', {}, { maxElements: 1 }), { limit: 'maxElements' });
  assert.throws(() => capture('<a><b/></a>', {}, { maxDepth: 1 }), { limit: 'maxDepth' });
});
