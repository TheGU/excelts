// Check the committed evidence table offline. The isolated 4.4.0 comparison
// also checks these line numbers against the original README.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { format } from 'prettier';
import { exampleReport } from './workflow-examples.mjs';
import { scanReadme, tableReport } from './workflow-tables.mjs';
import { tableEvidence } from './workflow-table-evidence.mjs';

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

const fixture = [
  '# Setup',
  '```md',
  '# Duplicate',
  '| code | data |',
  '| --- | --- |',
  '| a | b |',
  '```',
  '# Duplicate',
  '| Name | Value |',
  '| :--- | ---: |',
  '| Letter | undefined',
  '',
  '# Release History',
  '| Date | Changes |',
  '| --- | --- |',
  '| once | yes |',
].join('\r\n');

test('README tables respect fences, skipped sections and omitted trailing pipes', () => {
  const { sections, tables } = scanReadme(fixture, new Set(['Release History']));
  assert.deepEqual(sections.get('Setup'), { line: 1, openings: [2] });
  assert.deepEqual(tables, [
    { title: 'Duplicate', line: 9, columns: ['Name', 'Value'], rows: [['Letter', 'undefined']] },
  ]);
  assert.throws(
    () => scanReadme(fixture.replace('Letter | undefined', 'Letter'), new Set()),
    /README row 11/,
  );
});

test('table evidence rejects absent, duplicate and unknown README tables', () => {
  const { tables } = scanReadme(fixture, new Set(['Release History']));
  const evidence = new Map([[9, ['', '', 'Review this example']]]);
  assert.match(tableReport(tables, evidence).join('\n'), /Open \| Open/);
  for (const changed of [[], [...tables, ...tables], [{ ...tables[0], line: 55 }]]) {
    assert.throws(() => tableReport(changed, evidence), /README tables and evidence must match/);
  }
});

test('all 50 option tables and 309 body rows are tracked with current evidence', () => {
  const report = text.slice(text.indexOf('## Table evidence'), text.indexOf('## Example evidence'));
  const ranges = [...report.matchAll(/README\.md#L(\d+)-L(\d+)/g)];
  assert.equal(ranges.length, 50);
  assert.equal(
    ranges.reduce((sum, [, start, end]) => sum + Number(end) - Number(start) - 1, 0),
    309,
  );
  assert.deepEqual(
    ranges.map(([, start]) => Number(start)),
    [...tableEvidence.keys()],
  );
  for (const [line, [runtime, types, note]] of tableEvidence) {
    const row = report.split('\n').find((value) => value.includes('README.md#L' + line + '-'));
    for (const file of [runtime, types])
      if (file) {
        assert.ok(readFileSync('test/' + file).length);
        assert.ok(row.includes('(../test/' + file + ')'), file);
      }
    assert.ok(row.includes(note), note);
  }
  for (const name of [
    'centerContinuous',
    'textRotation',
    '-1 to -90',
    '&"font name"',
    'Letter = undefined',
    'Excel.ErrorValue.DivZero = #DIV/0!',
  ])
    assert.ok(report.includes(name), name);
});
