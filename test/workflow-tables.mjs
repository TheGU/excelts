// Read the pipe tables in the pinned README. This deliberately handles just
// its Markdown dialect and fails on a changed column count.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { tableEvidence } from './workflow-table-evidence.mjs';

function cells(line) {
  return line
    .trim()
    .replace(/^\||\|$/g, '')
    .split('|')
    .map((cell) => cell.trim());
}

export function scanReadme(text, skip) {
  const sections = new Map();
  const tables = [];
  const lines = text.split(/\r?\n/);
  let section;
  let title;
  let fenced = false;
  for (const [i, line] of lines.entries()) {
    if (line.trimStart().startsWith('```')) {
      if (!fenced && section) section.openings.push(i + 1);
      fenced = !fenced;
      continue;
    }
    if (fenced) continue;
    if (/^#{1,6} /.test(line)) {
      title = line
        .replace(/^#+ /, '')
        .split(/(?:\[⬆\])?\(#contents\)/)[0]
        .trim();
      assert.ok(!sections.has(title), title);
      section = { line: i + 1, openings: [] };
      sections.set(title, section);
      continue;
    }
    if (!section || skip.has(title) || !/^\s*\|\s*:?-{2,}:?\s*\|/.test(line)) continue;
    // A zero-based divider index is the one-based line of the header.
    const columns = cells(lines[i - 1]);
    const divider = cells(line);
    assert.ok(
      divider.length === columns.length && divider.every((value) => /^:?-{2,}:?$/.test(value)),
      'README divider ' + (i + 1),
    );
    const rows = [];
    for (let j = i + 1; lines[j]?.trimStart().startsWith('|'); j++) {
      const row = cells(lines[j]);
      assert.equal(row.length, columns.length, 'README row ' + (j + 1));
      rows.push(row);
    }
    assert.ok(rows.length, 'Empty README table ' + i);
    tables.push({ title, line: i, columns, rows });
  }
  assert.equal(fenced, false);
  return { sections, tables };
}

function entries({ title, columns, rows }) {
  if (title === 'Alignment') {
    return columns.map(
      (key, index) =>
        key +
        ' = ' +
        rows
          .map((row) => row[index])
          .filter(Boolean)
          .join(', '),
    );
  }
  if (columns.length === 2 && columns[0] === 'Name' && columns[1] === 'Value') {
    return rows.map(([key, value]) => key + ' = ' + value);
  }
  return rows.map(([key]) => key);
}

function link(file, extension) {
  if (!file) return 'Open';
  assert.ok(file.endsWith(extension) && readFileSync('test/' + file).length, file);
  return '[' + file + '](../test/' + file + ')';
}

export function tableReport(tables, evidence = tableEvidence) {
  assert.deepEqual(
    tables.map((table) => table.line),
    [...evidence.keys()],
    'README tables and evidence must match',
  );
  const count = tables.reduce((sum, table) => sum + table.rows.length, 0);
  return [
    '## Table evidence',
    '',
    'The ' +
      tables.length +
      ' tables below contain ' +
      count +
      ' body rows. Each link covers the header through the last row. The index lists the first column, keeps name and value pairs together and groups alignment choices by column. Each fixture is related to the table. Individual options, combinations and defaults still need review. Open means no fixture has been identified.',
    '',
    '| Reference | Rows | Fields or choices | Related runtime check | Related types | Review |',
    '| --- | ---: | --- | --- | --- | --- |',
    ...tables.map((table) => {
      const { line, title, rows } = table;
      const [runtime, types, note] = evidence.get(line);
      assert.ok(note, 'Missing review for table ' + line);
      const url =
        'https://github.com/exceljs/exceljs/blob/v4.4.0/README.md#L' +
        line +
        '-L' +
        (line + rows.length + 1);
      const keys = entries(table)
        .map((key) => '`' + key + '`')
        .join(', ');
      return [
        '',
        '[' + title + '](' + url + ')',
        rows.length,
        keys,
        link(runtime, '.mjs'),
        link(types, '.mts'),
        note,
        '',
      ]
        .join(' | ')
        .trim();
    }),
    '',
  ];
}
