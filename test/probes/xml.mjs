import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const candidate = createRequire(resolve(process.argv[2], 'package.json'));
for (const name of ['sax', 'saxes']) {
  const api = candidate(name);
  function parse(chunks, handlers) {
    const parser =
      name === 'sax'
        ? api.parser(true, { xmlns: true, strictEntities: true })
        : new api.SaxesParser({ xmlns: true });
    for (const [event, callback] of Object.entries(handlers)) {
      if (name === 'sax') parser['on' + event] = callback;
      else parser.on(event, callback);
    }
    for (const chunk of chunks) parser.write(chunk);
    parser.close();
  }
  let nodes = 0,
    attrs = 0,
    text = '',
    callbacks = 0;
  parse(['<r:root xmlns:r="urn:x">', '<r:it', 'em a="1">text</r:item>', '</r:root>'], {
    opentag(tag) {
      assert.equal(tag.uri, 'urn:x');
      nodes++;
      attrs += Object.keys(tag.attributes).length;
    },
    text(chunk) {
      text += chunk;
    },
  });
  assert.deepEqual([nodes, attrs, text], [2, 2, 'text']);
  assert.throws(() =>
    parse(['<a><b></a>'], {
      error(error) {
        throw error;
      },
    }),
  );
  assert.throws(
    () =>
      parse(['<!DOCTYPE r><r/>'], {
        doctype() {
          throw Error('reject DTD');
        },
      }),
    /reject DTD/,
  );
  assert.throws(
    () =>
      parse(['<a><b/></a>'], {
        opentag() {
          callbacks++;
          throw Error('cancel');
        },
      }),
    /cancel/,
  );
  assert.equal(callbacks, 1);
  const lengths = [];
  parse(['<r>', ...Array(20).fill('x'.repeat(4096)), '</r>'], {
    text(chunk) {
      lengths.push(chunk.length);
    },
  });
  console.log({
    name,
    nodes,
    attrs,
    malformedRejected: true,
    doctypeRejected: true,
    callbacks,
    lengths,
  });
}
