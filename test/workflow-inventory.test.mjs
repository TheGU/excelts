// Check the committed evidence table offline. The isolated 4.4.0 comparison
// also checks these line numbers against the original README.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { format } from 'prettier';
import { exampleReport } from './workflow-examples.mjs';

const text = readFileSync('docs/WORKFLOWS.md', 'utf8');
const section = text.slice(text.indexOf('## Example evidence'), text.indexOf('Regenerate with'));
const openings = Array.from(section.matchAll(/README\.md#L(\d+)\)/g), (m) => Number(m[1]));

test('all 99 published example blocks have a current evidence entry or a recorded gap', async () => {
  assert.equal(openings.length, 99);
  const rendered = await format(exampleReport(openings).join('\n'), { parser: 'markdown' });
  assert.equal(section.trim(), rendered.trim());
});

test('the example inventory rejects a missing, duplicated or unrecognized fence', () => {
  for (const changed of [openings.slice(1), [openings[0], ...openings], [...openings, 9999]]) {
    assert.throws(() => exampleReport(changed), /README fences and evidence must match/);
  }
});
