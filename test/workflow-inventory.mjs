// Classify headings from the published README without executing its examples.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { format } from 'prettier';
import { scanReadme, tableReport } from './workflow-tables.mjs';
import { exampleReport } from './workflow-examples.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const text = readFileSync(ref.resolve('exceljs/README.md'), 'utf8');
const skip = new Set([
  'ExcelJS',
  'Translations',
  'New Features!',
  'Contributions',
  "Let's chat together:",
  'Contents',
  'Release History',
]);
const { sections, tables } = scanReadme(text, skip);
const topics = new Map();
function track(titles, files, remaining) {
  for (const title of titles.split('|')) {
    assert.ok(sections.has(title), 'Unknown heading ' + title);
    assert.ok(!topics.has(title), 'Duplicate heading ' + title);
    const links = files
      .split(' ')
      .filter(Boolean)
      .map((file) => {
        const path = 'test/' + (file.includes('.') ? file : file + '.test.mjs');
        assert.ok(readFileSync(path).length > 0, path);
        return '[' + file + '](../' + path + ')';
      });
    topics.set(title, { links, remaining });
  }
}
track(
  'Installation|Importing|Interface',
  'packed.sh types.ts consumer-compatibility.mjs',
  'Private package. Verify final install name before release.',
);
track(
  'ES5 Imports',
  'import-paths compare-import-paths.mjs import-paths.mts import-paths.cts packed.sh',
  'Path aliases on modern Node only. Legacy syntax and polyfills remain open.',
);
track(
  'Browserify',
  'compare-browser-examples.mjs compare-browser-modules.mjs realm-bytes compare-realm-bytes.mjs browser browser-modules.cts packed.sh',
  'Standard and bare scripts omit polyfills. Legacy browsers remain open.',
);
const workbookExamples = 'compare-workbook-examples.mjs';
track(
  'Create a Workbook',
  workbookExamples + ' consumers/workbook.mts',
  'More combinations of initial options.',
);
track(
  'Set Workbook Properties',
  'metadata workbook-properties compare-workbook-properties.mjs themes compare-theme-family.mjs compare-workbook-model-inputs.mjs compare-model-imports.mjs compare-model-document.mjs consumers/workbook.mts ' +
    workbookExamples,
  'Custom metadata and timestamp precision.',
);
track(
  'Set Calculation Properties|Workbook Views',
  'workbook-views compare-model-document.mjs ' + workbookExamples,
  'Additional calculation flags and window behavior.',
);
track(
  'Add a Worksheet|Remove a Worksheet|Access Worksheets|Worksheet State',
  'sheets ownership compare-sheet-name-edits.mjs compare-sheet-order.mjs compare-worksheet-model-inputs.mjs compare-worksheet-model-identity.mjs compare-model-descriptors.mjs compare-sheet-options.mjs compare-worksheet-selectors.mjs ' +
    workbookExamples,
  'Sheet name validation. Prefer properties.tabColor with eight-digit ARGB.',
);
track(
  'Worksheet Properties',
  'metadata compare-property-edits.mjs compare-worksheet-properties.mjs compare-model-properties.mjs worksheet-properties ' +
    workbookExamples,
  'Extra worksheet properties and nonstandard formatting attributes.',
);
track(
  'Worksheet Metrics',
  'metadata grid compare-worksheet-metrics.mjs compare-merge-grid.mjs compare-range-model.mjs',
  'Edits to merge geometry.',
);
track(
  'Page Setup',
  'page-setup assignment-inputs.ts compare-paper-sizes.mjs compare-print-axes.mjs compare-page-examples.mjs compare-page-edits.mjs compare-model-page-margins.mjs compare-model-page-breaks.mjs compare-model-document.mjs compare-model-settings.mjs compare-commit-settings.mjs',
  'ExcelJS reads just the first area in a union. Check actual printers.',
);
track(
  'Headers and Footers',
  'compare-page-examples.mjs compare-header-edits.mjs compare-model-settings.mjs consumers/printing.mts',
  'Rendering and vendor-specific tokens.',
);
track(
  'Worksheet Views|Frozen Views|Split Views',
  'views compare-view-examples.mjs compare-zero-panes.mjs compare-view-edits.mjs compare-model-settings.mjs compare-selected-tabs.mjs consumers/views.mts',
  'Validate panes in desktop Excel.',
);
track(
  'Auto filters',
  'views compare-filter-sort.mjs compare-model-settings.mjs compare-custom-filters.mjs compare-filter-dates.mjs compare-filter-lists.mjs compare-view-examples.mjs compare-sheet-options.mjs compare-commit-settings.mjs consumers/views.mts',
  'Independent, color and icon sorts and other filter types.',
);
track(
  'Columns',
  'compare-column-examples.mjs compare-column-headers.mjs compare-column-definitions.mjs compare-column-resets.mjs compare-splice-replacements.mjs compare-column-shifts.mjs compare-column-extents.mjs compare-direct-columns.mjs compare-column-equivalence.mjs column-conversions compare-column-conversions.mjs compare-column-values.mjs compare-column-defaults.mjs compare-column-capture.mjs compare-column-keys.mjs compare-replaced-column-keys.mjs compare-decimal-column-keys.mjs column-operations compare-splice-styles.mjs consumers/columns.mts',
  'Splices keep row gaps sparse. Replacement keys bind to the new layout. XLSX drops key metadata.',
);
track(
  'Outline Levels',
  'compare-outline-examples.mjs consumers/outlines.mts',
  'ExcelJS drops grouped blank rows and can miss late settings while streaming.',
);
track(
  'Rows|Add Rows',
  'rows compare-row-examples.mjs row-implicit-addresses compare-row-implicit-addresses.mjs model-inputs compare-model-inputs.mjs compare-keyed-inputs.mjs compare-array-inputs.mjs array-inputs consumers/inserts.mts compare-model-page-breaks.mjs nested-appends compare-nested-appends.mjs consumers/rows.mts readback.py',
  'ExcelJS drops page breaks on reload. Check application-specific styles.',
);
track(
  'Worksheet.getRow',
  'rows merged-values merged-traversal compare-merge-walks.mjs compare-model-walks.mjs',
  'Check unusual object inputs and inherited properties.',
);
track(
  'Worksheet.eachRow',
  'traversal-mutation compare-merge-grid.mjs compare-merge-walks.mjs model-walks compare-model-walks.mjs consumers/inserts.mts readback.py',
  'ExcelJS drops the moved vertical merge on save.',
);
track(
  'Handling Individual Cells|Merged Cells',
  'formats compare-cell-examples.mjs compare-decimal-column-keys.mjs compare-cell-range-lookup.mjs compare-cell-forwarding.mjs cell-range-lookup compare-merge-corners.mjs compare-model-direct-links.mjs consumers/cells.mts',
  'Whole styles share references. Replacing a merged cell style detaches that cell.',
);
track('cell.model', 'cell-model lifecycle runtime', 'Address overloads and mutable handles.');
track(
  'Splice vs Merge',
  'merges merge-options merge-date-styles compare-merge-date-styles.mjs axis-merge-styles compare-axis-merge-styles.mjs model-merge-styles compare-model-merge-styles.mjs stream-merge-styles compare-stream-merge-styles.mjs implicit-merge-styles compare-implicit-merge-styles.mjs cleared-row-xml compare-cleared-row-xml.mjs row-merge-models compare-row-merge-models.mjs active-merge-lookups compare-active-merge-lookups.mjs compare-unmerge-positions.mjs compare-direct-rectangles.mjs compare-merge-grid.mjs compare-merge-walks.mjs compare-insert-merges.mjs compare-splice-merges.mjs compare-splice-columns-merged.mjs compare-row-splice-merges.mjs compare-splice-removed-merges.mjs removed-merges compare-grid-replacements.mjs',
  'Whole merges can move or be removed. Partial cuts remain restricted.',
);
track(
  'Insert Rows|Splice',
  'insert-appends compare-keyed-inputs.mjs consumers/rows.mts compare-array-inputs.mjs array-inputs compare-insert-reads.mjs compare-insert-appends.mjs compare-insert-examples.mjs compare-insert-merges.mjs compare-splice-merges.mjs compare-splice-columns-merged.mjs compare-row-splice-merges.mjs compare-splice-removed-merges.mjs removed-merges compare-splice-styles.mjs compare-splice-walks.mjs compare-splice-arguments.mjs splice-inputs compare-grid-replacements.mjs compare-splice-tables.mjs compare-splice-removed-tables.mjs removed-tables compare-splice-formulas.mjs compare-splice-removed-formulas.mjs removed-formulas consumers/inserts.mts',
  'Empty batch return and reference shifts differ.',
);
track(
  'Duplicate a Row',
  'duplicate-defaults compare-duplicate-defaults.mjs duplicate-merged duplicate-links compare-duplicate-links.mjs duplicate-formulas compare-duplicate-formulas.mjs duplicate-shared-tail compare-duplicate-shared-tail.mjs compare-merge-grid.mjs compare-insert-merges.mjs compare-duplicate-styles.mjs consumers/inserts.mts',
  'Overwrite is the runtime default. ExcelTS keeps styles for an omitted count. Multi-row masters remain restricted.',
);
track(
  'Defined Names',
  'compare-validation-examples.mjs consumers/validation.mts compare-callbacks.mjs compare-name-shapes.mjs compare-name-model.mjs compare-local-names.mjs compare-name-targets.mjs compare-name-constants.mjs compare-name-expressions.mjs compare-name-selectors.mjs compare-name-flags.mjs compare-return-records.mjs compare-name-walks.mjs compare-matrix-views.mjs compare-matrix-arrays.mjs compare-matrix-grid.mjs compare-matrix-push.mjs compare-matrix-front.mjs compare-matrix-reverse.mjs compare-matrix-copy.mjs compare-matrix-fill.mjs compare-matrix-pop.mjs compare-matrix-tail-splice.mjs compare-matrix-replacements.mjs compare-matrix-shifts.mjs compare-matrix-row-shifts.mjs compare-matrix-points.mjs compare-location-forwarding.mjs consumers/named.mts compare-matrix-registries.mjs compare-matrix-template.mjs',
  'Additional named formula syntax and general array mutations on views.',
);
track(
  'Data Validations',
  'compare-validation-examples.mjs assignment-inputs.ts compare-validation-booleans.mjs compare-validation-time.mjs compare-validation-edits.mjs compare-validation-any.mjs compare-validation-model.mjs compare-validation-links.mjs compare-validation-ranges.mjs compare-validation-areas.mjs compare-commit-settings.mjs consumers/validation.mts',
  'Writes error as stop. Groups adjacent equal rules and preserves distinct date limits. Validation map replacement checks ranges and copies membership.',
);
track(
  'Cell Comments|Cell Comments Properties|Cell Comments Margins|Supported Margins Properties|Cell Comments Protection|Supported Protection Properties|Cell Comments EditAs',
  'compare-note-examples.mjs note-defaults compare-note-defaults.mjs compare-empty-notes.mjs compare-note-edits.mjs compare-note-positions.mjs compare-note-margins.mjs assignment-inputs assignment-inputs.ts consumers/notes.mts',
  'Blank-cell reloads, generated anchors and custom VML shapes differ.',
);
track(
  'Tables|Table Properties|Table Column Properties|Modifying Tables',
  'compare-table-examples.mjs compare-array-inputs.mjs array-inputs compare-model-loaded-tables.mjs compare-splice-removed-tables.mjs removed-tables compare-calculated-columns.mjs compare-table-commit.mjs compare-table-handles.mjs compare-table-filter-lists.mjs compare-custom-filters.mjs compare-filter-dates.mjs compare-table-filter-edits.mjs compare-table-display-name.mjs compare-return-records.mjs compare-table-styles.mjs compare-model-table-styles.mjs table-column-dxf compare-table-column-dxf.mjs compare-table-live-dxf.mjs consumers/tables.mts',
  'Strict edit bounds. No calculated column fill-down or sorting.',
);
track(
  'Table Style Properties|Table Style Themes',
  'tables table-xml compare.mjs compare-sparse-table-rows.mjs compare-short-table-rows.mjs compare-table-appearance.mjs compare-table-style-input.mjs compare-model-table-styles.mjs compare-model-loaded-tables.mjs compare-model-written-styles.mjs consumers/tables.mts readback.py',
  'ExcelJS rejects sparse frozen styles and its theme getter reads a different field.',
);
track(
  'Totals Functions',
  'tables compare-table-caches.mjs compare-table-totals.mjs compare-table-leading-column.mjs table-calculation.mjs consumers/tables.mts',
  'Corrected SUBTOTAL codes. First-column functions and later labels differ.',
);
track(
  'Styles|Number Formats|Fonts|Alignment',
  'compare-builtin-formats.mjs compare-unstyled-cells.mjs compare-empty-formats.mjs compare-partial-colors.mjs compare-accounting-formats.mjs compare-model-formats.mjs compare-format-escapes.mjs compare-locale-formats.mjs compare-style-examples.mjs compare-column-defaults.mjs compare-live-fonts.mjs compare-live-styles.mjs compare-shared-styles.mjs compare-model-sharing.mjs compare-model-axis-styles.mjs compare-model-subfields.mjs compare-model-gradients.mjs compare-model-components.mjs compare-style-components.mjs consumers/styles.mts',
  'Style index sharing is local to a document load. Application rendering needs checks.',
);
const decoration = 'compare-decoration-examples.mjs consumers/decoration.mts';
const liveDecoration = decoration + ' compare-live-styles.mjs';
track(
  'Borders|Cell Protection',
  liveDecoration,
  'Rendered appearance and sheet protection settings.',
);
track(
  'Fills|Pattern Fills|Gradient Fills',
  liveDecoration,
  'Six-digit RGB gains opaque alpha on export. Check rendered palette and gradients.',
);
track(
  'Rich Text|Rich Text Value',
  decoration +
    ' compare-rich-edits.mjs compare-model-rich-text.mjs compare-empty-rich-text.mjs compare-phonetic-strings.mjs',
  'Guides are discarded. ExcelJS can reuse one rich string index in streams.',
);
track(
  'Conditional Formatting|Expression',
  'conditional-formatting compare-outline-examples.mjs compare-conditional-filters.mjs compare-conditional-edits.mjs compare-conditional-model.mjs compare-model-loaded-tables.mjs compare-model-written-styles.mjs compare-conditional-style-model.mjs consumers/outlines.mts',
  'ExcelJS can assign duplicate priorities. Check desktop rendering.',
);
track(
  'Cell Is|Top 10|Above Average|Contains Text',
  'conditional-formatting compare-boolean-rules.mjs compare-conditional-operators.mjs consumers/outlines.mts readback.py',
  'ExcelJS can omit text and default flags. Check desktop rendering.',
);
track(
  'Color Scale',
  'visual-rules compare-color-scales.mjs consumers/outlines.mts readback.py',
  'ExcelJS loses formula thresholds on read. Check desktop rendering.',
);
track(
  'Data Bar',
  'visual-rules compare-bar-links.mjs readback.py',
  'Desktop rendering and unrelated extensions.',
);
track(
  'Icon Set',
  'visual-rules compare-icon-families.mjs consumers/outlines.mts readback.py',
  'Default traffic lights use the standard family name. ExcelJS assigns positional IDs.',
);
track(
  'Time Period',
  'time-period compare-time-periods.mjs consumers/outlines.mts readback.py',
  'Locale and time-zone boundary cases.',
);
track(
  'Images|Add Image to Workbook|Add image background to worksheet|Add image over a range|Add image to a cell|Add image with hyperlinks',
  'compare-image-examples.mjs compare-return-records.mjs compare-anchor-edits.mjs compare-anchor-worksheet.mjs constructor-fields compare-constructor-fields.mjs compare-image-model.mjs compare-placement-edits.mjs compare-model-placements.mjs compare-media.mjs compare-media-edits.mjs compare-model-media.mjs realm-bytes compare-realm-bytes.mjs consumers/images.mts',
  'Standalone absolute anchors, effects, cropping and linked images.',
);
track(
  'Sheet Protection|Sheet Protection Options',
  'compare-protection-examples.mjs compare-commit-settings.mjs consumers/protection.mts',
  'Desktop permission behavior and other verifier formats.',
);
track(
  'File I/O|XLSX',
  'load base64-input compare-base64-input.mjs part-input compare-part-input.mjs ignore-nodes compare-xlsx-examples.mjs compare-adapter-owners.mjs',
  'Unknown OOXML part preservation and resource limits.',
);
track(
  'Reading XLSX',
  'compare-ignore-nodes.mjs compare-xlsx-examples.mjs legacy-input compare-legacy-input.mjs compare-base-streams.mjs',
  'Manual row breaks and extension fallbacks.',
);
track(
  'Writing XLSX',
  'xlsx write-options document-output compare-xlsx-examples.mjs compare-base-streams.mjs',
  'More ZIP options and preservation of external extensions.',
);
track(
  'CSV',
  'csv compare-csv-selectors.mjs compare-csv-dates.mjs compare-csv-repeated-dates.mjs compare-csv-weekdays.mjs compare-csv-literal-tokens.mjs compare-csv-conversion-order.mjs compare-csv-values.mjs compare-adapter-owners.mjs',
  'Header object behavior, strict column handling and additional date formats.',
);
track(
  'Reading CSV',
  'compare-csv-examples.mjs consumers/csv.mts csv csv-cancellation compare-csv-blank-records.mjs compare-csv-mappers.mjs compare-csv-parser-options.mjs compare-csv-parser.mjs compare-csv-input-encoding.mjs legacy-input compare-legacy-input.mjs compare-base-streams.mjs',
  'Header object behavior and strict column handling.',
);
track(
  'Writing CSV',
  'compare-csv-examples.mjs csv-merge-io document-output compare-csv-mappers.mjs compare-csv-output-options.mjs compare-csv-formatter.mjs consumers/csv.mts compare-base-streams.mjs',
  'Cached formula results and punctuation in quote strings.',
);
track(
  'Streaming I/O|Streaming XLSX|Streaming XLSX Writer',
  'compare-writer-examples.mjs writer-destinations compare-writer-destinations.mjs compare-memory-events.mjs compare-memory-controls.mjs compare-memory-zero-read.mjs compare-worksheet-chunks.mjs compare-worksheet-controls.mjs compare-worksheet-destroy.mjs stream-sheet-destroy compare-stream-sheet-destroy.mjs compare-worksheet-buffer.mjs compare-worksheet-read.mjs compare-worksheet-pipe.mjs compare-worksheet-encodings.mjs compare-worksheet-indexes.mjs compare-writer-startup.mjs compare-writer-model.mjs compare-writer-archive.mjs compare-stream-styles.mjs compare-column-defaults.mjs compare-column-capture.mjs compare-writer-collections.mjs compare-writer-fields.mjs compare-nested-writer-fields.mjs compare-writer-styles-xml.mjs compare-sheet-options.mjs compare-string-switching.mjs compare-zip64.mjs compare-zlib.mjs compare-zip-times.mjs consumers/writer.mts',
  'Live output, large ZIP64, zlib modes and [style transforms](STREAMING.md#writer-style-transforms).',
);
track(
  'Streaming XLSX Reader|Readable stream',
  'compare-reader-examples.mjs compare-reader-fields.mjs reader-model compare-reader-model.mjs compare-reader-model-inputs.mjs reader-order compare-reader-order.mjs reader-styles-xml compare-reader-styles-xml.mjs reader-style-registration compare-reader-style-registration.mjs compare-reader-style-transforms.mjs hyperlink-reader compare-hyperlink-reader.mjs worksheet-input compare-worksheet-input.mjs worksheet-modes compare-worksheet-modes.mjs worksheet-strings compare-worksheet-strings.mjs worksheet-styles compare-worksheet-styles.mjs worksheet-link-ranges compare-worksheet-link-ranges.mjs compare-stream-sheet-destroy.mjs compare-reader-surface.mjs compare-stream-styles.mjs consumers/reader.mts',
  'Staged input and temporary file lifetime.',
);
track(
  'Iterating over all events',
  'compare-reader-examples.mjs compare-reader-events.mjs consumers/reader.mts node-events.ts',
  'ExcelJS skips shared string callbacks. ExcelTS supports the documented loop.',
);
track(
  'Browser|Testing with Puppeteer',
  'packed.sh browser.py',
  'Other browser engines and bundlers.',
);
track(
  'Prebundled|Caveats|Dist Folder',
  'compare-browser-examples.mjs package-contents.mjs packed.sh',
  'Readable and minified ExcelTS globals with standard and bare filenames. No legacy builds.',
);
track(
  'Value Types|Null Value|Number Value|String Value|Boolean Value|Error Value',
  'compare-value-examples.mjs compare-value-edits.mjs compare-model-errors.mjs compare-extended-errors.mjs consumers/values.mts',
  'Boolean CSV helper return type and cached result differences.',
);
track(
  'Merge Cell',
  'merges lifecycle merge-options direct-rectangles compare-direct-rectangles.mjs compare-model-direct-links.mjs compare-duplicate-links.mjs compare-inherited-merges.mjs compare-cell-display.mjs readback.py',
  'Buffered output preserves complete direct rectangles. Streaming omits direct links.',
);
track(
  'Date Value',
  'compare-value-examples.mjs compare-clock-serials.mjs compare-model-dates.mjs realm-dates compare-realm-dates.mjs compare-model-document.mjs dates consumers/values.mts',
  'Calendar boundaries, 1904 validation offsets and date formatting.',
);
track(
  'Hyperlink Value',
  'compare-value-examples.mjs compare-value-edits.mjs compare-axis-links.mjs consumers/values.mts internal-links',
  'ExcelJS drops tooltips on read and omits them in streaming output.',
);
track(
  'Formula Value|Formula Type|Array Formula',
  'compare-formula-examples.mjs compare-shared-expressions.mjs compare-null-formulas.mjs compare-fill-callbacks.mjs compare-fill-matrices.mjs compare-formula-corners.mjs compare-formula-names.mjs compare-value-edits.mjs compare-splice-removed-formulas.mjs compare-duplicate-formulas.mjs compare-duplicate-shared-tail.mjs consumers/formulas.mts',
  'External link parts. No calculation engine.',
);
track(
  'Shared Formula',
  'compare-model-written-formulas.mjs compare-shared-expressions.mjs compare-null-formulas.mjs compare-formula-examples.mjs compare-fill-callbacks.mjs compare-fill-matrices.mjs compare-formula-corners.mjs compare-formula-names.mjs compare-value-edits.mjs compare-splice-removed-formulas.mjs compare-duplicate-formulas.mjs compare-duplicate-shared-tail.mjs consumers/formulas.mts',
  'ExcelJS can shift names and header text and leave whole axes fixed.',
);
track(
  'Interface Changes|0.1.0|0.1.1|0.2.44',
  'rows cell-model runtime',
  'Historical notes. Target the 4.4.0 runtime.',
);
track(
  'Config',
  'runtime promise-provider.mjs',
  'Promise subclass and Bluebird tested. The reference Node build omits config.',
);
track('Known Issues', 'grid-editing packed.sh', 'Follow issues specific to the source release.');

const records = [];
const openings = [];
for (const [title, data] of sections) {
  if (skip.has(title)) continue;
  const task = topics.get(title);
  assert.ok(task, 'Classify ' + title);
  const url = 'https://github.com/exceljs/exceljs/blob/v4.4.0/README.md#L' + data.line;
  records.push(
    '| [' +
      title +
      '](' +
      url +
      ') | ' +
      data.openings.length +
      ' | ' +
      (task.links.join(', ') || 'Open') +
      ' | ' +
      task.remaining +
      ' |',
  );
  openings.push(...data.openings);
}
assert.equal(sections.size, topics.size + skip.size);
const report = await format(
  [
    '# Documented workflows',
    '',
    'The published ExcelJS 4.4.0 README contains ' +
      topics.size +
      ' tracked headings and ' +
      openings.length +
      ' fenced blocks under those headings. This includes section introductions, examples, option tables and migration notes. The project title, translations, announcements, contribution links, contents and release history are excluded.',
    '',
    'Each row links to the reference section and nearby local checks. A link identifies related evidence only. It does not certify every option or example. Counted blocks are assigned to their nearest preceding heading. They are never executed by this scanner. The [table evidence](#table-evidence) indexes documented fields and choices. The [example evidence](#example-evidence) lists runtime and type checks for each block, including the setup and legacy gaps. See the [feature inventory](FEATURES.md), [runtime scan](RUNTIME-GAPS.md) and [declaration scan](API-GAPS.md) for complementary checks.',
    '',
    '| Reference | Blocks | Related checks | Remaining checks or differences |',
    '| --- | ---: | --- | --- |',
    ...records,
    '',
    ...tableReport(tables),
    ...exampleReport(openings),
    'Regenerate with `node test/workflow-inventory.mjs "$prefix" >docs/WORKFLOWS.md`. Set `CHECK_INVENTORY=1` and omit the redirection to verify the committed report. The scanner rejects unclassified headings, missing linked tests and unmapped or duplicate table and example lines.',
    '',
  ].join('\n'),
  { parser: 'markdown' },
);
if (process.env.CHECK_INVENTORY) assert.equal(report, readFileSync('docs/WORKFLOWS.md', 'utf8'));
else process.stdout.write(report);
