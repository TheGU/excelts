// ExcelJS 4.4.0 README opening fences. Keep examples distinct from the
// surrounding option tables and from entire API families.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

export function exampleReport(openings) {
  const blocks = new Map();
  function add(line, summary, runtime, types, category = 'API') {
    assert(!blocks.has(line), 'Duplicate example at line ' + line);
    assert(summary);
    if (category === 'API') assert(runtime && types, 'Missing evidence at line ' + line);
    blocks.set(line, { summary, runtime, types, category });
  }
  function examples(suite, fixture, cases) {
    for (const [line, summary] of cases)
      add(line, summary, 'compare-' + suite + '-examples.mjs', 'consumers/' + fixture + '.mts');
  }

  add(
    15,
    'Install a local tarball. Registry publication is disabled.',
    'packed.sh',
    'types.ts',
    'Setup',
  );
  add(179, 'Import with CommonJS.', 'compare-import-paths.mjs', 'consumers/commonjs.cts');
  add(
    187,
    'Use the historical ES5 import path on modern Node.',
    'compare-import-paths.mjs',
    'import-paths.cts',
  );
  add(196, 'The legacy core-js and regenerator setup is untested.', null, null, 'Legacy');
  add(211, 'The IE 11 regular expression shim is untested.', null, null, 'Legacy');
  add(
    234,
    'Load the standard bundle. The external polyfill script is untested.',
    'compare-browser-examples.mjs',
    'browser-modules.cts',
  );
  add(
    240,
    'Load the bare bundle in a modern browser.',
    'compare-browser-examples.mjs',
    'browser-modules.cts',
  );
  examples('workbook', 'workbook', [
    [250, 'Create a workbook.'],
    [256, 'Set author metadata and timestamps.'],
    [264, 'Use the 1904 date system.'],
    [271, 'Request full calculation on load.'],
    [280, 'Configure workbook windows and the active sheet.'],
    [291, 'Add a named worksheet.'],
    [299, 'Create sheets with options. ExcelTS rejects the seven-digit tab color.'],
    [326, 'Remove a worksheet by ID.'],
    [335, 'Enumerate sheets and look them up by name, ID or position.'],
    [363, 'Change visibility, including veryHidden.'],
    [378, 'Configure and edit worksheet properties.'],
  ]);
  examples('page', 'printing', [
    [417, 'Set print layout, margins, areas and titles.'],
    [499, 'Configure page headers and footers.'],
  ]);
  examples('view', 'views', [
    [595, 'Freeze rows and columns.'],
    [612, 'Split panes at explicit offsets.'],
    [622, 'Set a filter with an A1 range.'],
    [629, 'Set a filter with string or numeric endpoints.'],
  ]);
  examples('column', 'columns', [[662, 'Define, edit, traverse and splice columns.']]);
  examples('row', 'rows', [
    [734, 'Read and edit rows, sparse values and cell collections.'],
    [823, 'Append individual rows and batches with style options.'],
  ]);
  examples('cell', 'cells', [
    [863, 'Read a cell, its display text and HTML.'],
    [882, 'Merge, inspect shared styles and unmerge cells.'],
  ]);
  examples('insert', 'inserts', [
    [910, 'Insert individual rows and batches with style modes.'],
    [965, 'Splice worksheet rows and cells within a row.'],
  ]);
  add(
    991,
    'Duplicate rows. Omitting insert overwrites despite the README default. Upstream types require all arguments.',
    'compare-duplicate-defaults.mjs',
    'consumers/inserts.mts',
  );
  examples('validation', 'validation', [
    [1019, 'Assign and inspect cell names.'],
    [1060, 'Apply validation rules and messages.'],
  ]);
  examples('note', 'notes', [
    [1124, 'Write plain and formatted notes.'],
    [1167, 'Set note margins.'],
    [1187, 'Change note protection.'],
    [1208, 'Set note positioning behavior.'],
  ]);
  examples('table', 'tables', [
    [1224, 'Create a table with headers, totals and styles.'],
    [1341, 'Commit header and total visibility changes.'],
    [1356, 'Move the table.'],
    [1368, 'Remove and add data rows.'],
    [1386, 'Remove and add table columns.'],
    [1405, 'Edit column metadata, totals and styles.'],
  ]);
  examples('style', 'styles', [
    [1437, 'Apply styles to cells, rows and columns.'],
    [1470, 'Assign number formats.'],
    [1482, 'Set fonts and edit shared style objects.'],
    [1534, 'Configure alignment and rotation.'],
  ]);
  examples('decoration', 'decoration', [
    [1567, 'Set edge and diagonal borders.'],
    [1607, 'Create pattern and gradient fills.'],
    [1713, 'Read formatted runs as rich text.'],
    [1737, 'Set locked and hidden cell flags.'],
    [2761, 'Store a rich text value.'],
  ]);
  examples('outline', 'outlines', [
    [1773, 'Apply a conditional checkerboard expression.'],
    [1939, 'Define column outlines at creation.'],
    [1948, 'Change row and column outline levels.'],
    [1954, 'Set worksheet outline levels.'],
    [1963, 'Observe collapse state as levels change.'],
    [1975, 'Set outline summary placement.'],
  ]);
  examples('image', 'images', [
    [1996, 'Register images from files, buffers and base64.'],
    [2021, 'Apply an image as a sheet background.'],
    [2031, 'Place an image over an A1 range.'],
    [2041, 'Use fractional cell coordinates.'],
    [2058, 'Control image movement and sizing.'],
    [2070, 'Anchor a fixed-size image to a cell.'],
    [2081, 'Add an image hyperlink and tooltip.'],
  ]);
  examples('protection', 'protection', [
    [2096, 'Protect a worksheet with a password.'],
    [2102, 'Remove sheet protection.'],
  ]);
  examples('xlsx', 'constructors', [
    [2149, 'Read XLSX from file, stream or buffer with selective import.'],
    [2180, 'Write XLSX to a file, stream or buffer.'],
  ]);
  examples('csv', 'csv', [
    [2205, 'Read CSV with date formats, mapping and parser options.'],
    [2284, 'Write CSV with sheet selection, dates and mapping.'],
  ]);
  examples('writer', 'writer', [
    [2385, 'Construct a streaming workbook writer.'],
    [2409, 'Commit an appended row.'],
    [2419, 'Merge across rows before committing.'],
    [2429, 'Commit a streaming worksheet.'],
    [2437, 'Commit the workbook and remaining sheets.'],
  ]);
  examples('reader', 'reader', [
    [2459, 'Iterate worksheets and rows asynchronously.'],
    [2474, 'Read parsed events. The fixture uses next() for upstream types.'],
    [2497, 'Listen for reader events. The fixture guards on() because upstream types omit it.'],
  ]);
  examples('value', 'values', [
    [2556, 'Store a null cell.'],
    [2575, 'Store a number.'],
    [2588, 'Store a string.'],
    [2600, 'Store a date.'],
    [2611, 'Store hyperlinks and tooltips.'],
    [2776, 'Store a boolean.'],
    [2787, 'Store spreadsheet errors.'],
  ]);
  examples('formula', 'formulas', [
    [2637, 'Store formula records and cached results.'],
    [2644, 'Read formula and result getters.'],
    [2665, 'Declare a shared formula master.'],
    [2676, 'Link a follower to its master.'],
    [2685, 'Read the translated expression.'],
    [2691, 'Fill a shared formula from an array.'],
    [2701, 'Fill a shared formula with a callback.'],
    [2710, 'Identify master and shared formula types.'],
    [2734, 'Assign an array formula master.'],
    [2748, 'Fill an array formula range.'],
  ]);
  add(
    2841,
    'Inject a Promise provider. The ExcelJS Node build lacks config.',
    'promise-provider.mjs',
    'types.ts',
    'ExcelTS only',
  );
  add(
    2869,
    'Installing fontconfig for Puppeteer is an environment instruction.',
    null,
    null,
    'Setup',
  );

  assert.deepEqual(
    [...blocks.keys()].sort((a, b) => a - b),
    openings,
    'README fences and evidence must match',
  );
  const counts = new Map();
  const links = new Map();
  function link(file) {
    if (!file) return '—';
    if (!links.has(file)) {
      assert(readFileSync('test/' + file).length > 0, file);
      links.set(file, '[' + file.split('/').at(-1) + '](../test/' + file + ')');
    }
    return links.get(file);
  }
  const rows = openings.map((line) => {
    const { summary, runtime, types, category } = blocks.get(line);
    counts.set(category, (counts.get(category) ?? 0) + 1);
    return (
      '| [' +
      line +
      '](https://github.com/exceljs/exceljs/blob/v4.4.0/README.md#L' +
      line +
      ') | ' +
      category +
      ' | ' +
      summary +
      ' | ' +
      link(runtime) +
      ' | ' +
      link(types) +
      ' |'
    );
  });
  return [
    '## Example evidence',
    '',
    [...counts].map(([name, n]) => name + ' (' + n + ')').join(' · '),
    '',
    'Each line links to the opening fence of one example. API rows identify a runtime comparison and a type fixture for the workflow. They do not guarantee that every option matches. The checks use local inputs and record differences. The scanner never runs code from the README.',
    '',
    'The [consumer compiler](../test/consumer-compatibility.mjs) checks files under test/consumers against both libraries. Other type fixtures target ExcelTS and are checked by the [packed test](../test/packed.sh). Setup rows describe installation. Legacy rows identify missing platform coverage.',
    '',
    '| Line | Scope | Behavior or limitation | Runtime | Type fixture |',
    '| ---: | --- | --- | --- | --- |',
    ...rows,
    '',
  ];
}
