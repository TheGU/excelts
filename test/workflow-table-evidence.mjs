// ExcelJS 4.4.0 README header line, then related runtime and migration fixtures
// and the next check. Keep source order so moved or duplicate tables fail.
export const tableEvidence = new Map([
  [
    392,
    [
      'compare-worksheet-properties.mjs',
      'consumers/workbook.mts',
      'Six defaults and custom values checked. Missing sheetFormatPr keeps ExcelTS creation defaults',
    ],
  ],
  [
    405,
    [
      'compare-worksheet-metrics.mjs',
      'consumers/named.mts',
      'All four counts checked for gaps, blanks, merges and reload',
    ],
  ],
  [
    450,
    [
      'compare-page-examples.mjs',
      'consumers/printing.mts',
      'Scale with both fit dimensions checked. Verify printer behavior separately',
    ],
  ],
  [
    474,
    [
      'compare-paper-sizes.mjs',
      'consumers/printing.mts',
      'All 14 choices checked. Only ExcelTS declares A3 by name',
    ],
  ],
  [
    532,
    [
      'compare-header-edits.mjs',
      'consumers/printing.mts',
      'Both flags and all six fields checked. Verify printed odd and even pages',
    ],
  ],
  [
    545,
    [
      'compare-page-examples.mjs',
      'consumers/printing.mts',
      'All 16 commands checked as text. Header artwork and rendering remain open',
    ],
  ],
  [
    573,
    [
      'compare-view-examples.mjs',
      'consumers/views.mts',
      'Display defaults and right-to-left zoom checked. Verify the layout in desktop Excel',
    ],
  ],
  [
    589,
    [
      'compare-zero-panes.mjs',
      'consumers/views.mts',
      'Zero offsets, A1 origin and selection checked. Verify rendering at grid boundaries',
    ],
  ],
  [
    605,
    [
      'compare-zero-panes.mjs',
      'consumers/views.mts',
      'Zero offsets and selection checked. ExcelJS truncates fractional splits',
    ],
  ],
  [
    856,
    [
      'compare-row-examples.mjs',
      'consumers/rows.mts',
      'Compare inherited styles on empty cells and sparse arrays',
    ],
  ],
  [
    957,
    [
      'compare-insert-examples.mjs',
      'consumers/inserts.mts',
      'Compare original and inherited styles at worksheet boundaries',
    ],
  ],
  [
    983,
    [
      'compare-splice-arguments.mjs',
      'consumers/inserts.mts',
      'Check omitted counts and sparse inserts across rows and columns',
    ],
  ],
  [
    1006,
    [
      'compare-duplicate-defaults.mjs',
      'consumers/inserts.mts',
      'Check the default insert mode with existing styles and merges',
    ],
  ],
  [
    1039,
    [
      'compare-validation-examples.mjs',
      'consumers/validation.mts',
      'All five listed types and date checked. Review formula-based bounds',
    ],
  ],
  [
    1049,
    [
      'compare-validation-examples.mjs',
      'consumers/validation.mts',
      'All eight operators checked on whole numbers. Review decimal and date bounds',
    ],
  ],
  [
    1156,
    [
      'compare-note-examples.mjs',
      'consumers/notes.mts',
      'Check sparse comment defaults when only texts are supplied',
    ],
  ],
  [
    1176,
    [
      'compare-note-edits.mjs',
      'consumers/notes.mts',
      'Check default and custom inset modes and margin precision',
    ],
  ],
  [
    1196,
    [
      'compare-note-edits.mjs',
      'consumers/notes.mts',
      'Check omitted locked and lockText flags independently',
    ],
  ],
  [
    1212,
    [
      'compare-note-positions.mjs',
      'consumers/notes.mts',
      'Check all editAs values on comments with custom anchors',
    ],
  ],
  [
    1256,
    [
      'compare-table-examples.mjs',
      'consumers/tables.mts',
      'Review table property defaults and invalid combinations',
    ],
  ],
  [
    1272,
    [
      'compare-table-appearance.mjs',
      'consumers/tables.mts',
      'Check theme defaults and all four appearance flags together',
    ],
  ],
  [
    1285,
    [
      'compare-table-examples.mjs',
      'consumers/tables.mts',
      'Review column property edge cases and totals interactions',
    ],
  ],
  [
    1300,
    [
      'compare-table-totals.mjs',
      'consumers/tables.mts',
      'Check all totals function outputs and formulas',
    ],
  ],
  [
    1517,
    [
      'compare-style-examples.mjs',
      'consumers/styles.mts',
      'Review font property combinations outside examples',
    ],
  ],
  [
    1554,
    [
      'compare-style-examples.mjs',
      'consumers/styles.mts',
      'Check alignment rotation and reading order edge cases',
    ],
  ],
  [
    1657,
    [
      'compare-decoration-examples.mjs',
      'consumers/decoration.mts',
      'Review pattern fill values and invalid combinations',
    ],
  ],
  [
    1692,
    [
      'compare-decoration-examples.mjs',
      'consumers/decoration.mts',
      'Review gradient stops and boundary values',
    ],
  ],
  [
    1746,
    [
      'compare-style-components.mjs',
      'consumers/decoration.mts',
      'Check default locked and hidden values on styled cells',
    ],
  ],
  [
    1789,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Review conditional formatting rule types not covered by examples',
    ],
  ],
  [
    1802,
    [
      'compare-conditional-edits.mjs',
      'consumers/outlines.mts',
      'Check expression rule inputs and formula edge cases',
    ],
  ],
  [
    1811,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Check cell comparison rule inputs and operators',
    ],
  ],
  [
    1821,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Review all cell comparison operator mappings',
    ],
  ],
  [
    1831,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Check top ten rule boundaries and tie handling',
    ],
  ],
  [
    1842,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Review above average options and threshold behavior',
    ],
  ],
  [
    1851,
    [
      'compare-color-scales.mjs',
      'consumers/outlines.mts',
      'Check color scale thresholds and stop ordering',
    ],
  ],
  [
    1861,
    [
      'compare-icon-families.mjs',
      'consumers/outlines.mts',
      'Review icon set thresholds and reverse behavior',
    ],
  ],
  [
    1874,
    ['compare-bar-links.mjs', 'consumers/outlines.mts', 'Check data bar bounds and display flags'],
  ],
  [
    1892,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Review text matching and formula behavior',
    ],
  ],
  [
    1902,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Check text operator matching semantics',
    ],
  ],
  [
    1912,
    [
      'compare-time-periods.mjs',
      'consumers/outlines.mts',
      'Review time period boundary dates and locale behavior',
    ],
  ],
  [
    1921,
    [
      'compare-time-periods.mjs',
      'consumers/outlines.mts',
      'Check each documented time period against reference behavior',
    ],
  ],
  [
    2052,
    [
      'compare-image-examples.mjs',
      'consumers/images.mts',
      'Compare omitted and explicit editAs values for image ranges',
    ],
  ],
  [
    2118,
    [
      'compare-protection-examples.mjs',
      'consumers/protection.mts',
      'Check each protection option and default',
    ],
  ],
  [
    2145,
    [
      'compare-ignore-nodes.mjs',
      'consumers/constructors.mts',
      'Compare ignored nodes individually and in combination',
    ],
  ],
  [
    2198,
    [
      'compare-csv-examples.mjs',
      'consumers/csv.mts',
      'Review CSV read option fields and missing type coverage',
    ],
  ],
  [
    2273,
    [
      'compare-csv-examples.mjs',
      'consumers/csv.mts',
      'Review CSV write option fields and missing type coverage',
    ],
  ],
  [
    2372,
    [
      'compare-writer-examples.mjs',
      'consumers/writer.mts',
      'Check output precedence and the supported subset of ZIP options',
    ],
  ],
  [
    2449,
    [
      'compare-reader-examples.mjs',
      'consumers/reader.mts',
      'Check streaming reader arguments and cancellation behavior',
    ],
  ],
  [
    2717,
    [
      'compare-formula-examples.mjs',
      'consumers/formulas.mts',
      'Check numeric values and classification of cells without formulas',
    ],
  ],
  [
    2794,
    [
      'compare-value-examples.mjs',
      'consumers/values.mts',
      'Compare each named constant with its error code and serialized value',
    ],
  ],
]);
