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
      'Sparse inputs and inherited row styles checked. Include empty boundary cells in further style comparisons',
    ],
  ],
  [
    957,
    [
      'compare-insert-examples.mjs',
      'consumers/inserts.mts',
      'Insert modes and reload checked. Mixed sparse and merged boundary rows still need review',
    ],
  ],
  [
    983,
    [
      'compare-splice-arguments.mjs',
      'consumers/inserts.mts',
      'Rest arguments, formulas and falsy values checked. Column splices preserve values ExcelJS can drop',
    ],
  ],
  [
    1006,
    [
      'compare-duplicate-defaults.mjs',
      'consumers/inserts.mts',
      'Default overwrite and omitted amount checked. Copies inserted inside a taller merge extend it',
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
      'compare-note-defaults.mjs',
      'consumers/notes.mts',
      'Single and double runs checked in 30 combinations. ExcelJS drops single-run settings on reload',
    ],
  ],
  [
    1176,
    [
      'compare-note-defaults.mjs',
      'consumers/notes.mts',
      'Auto and custom modes, omitted fields and nondefault insets checked through a second save',
    ],
  ],
  [
    1196,
    [
      'compare-note-defaults.mjs',
      'consumers/notes.mts',
      'Each flag checked alone and with both omitted. Enforcement on a protected sheet requires Excel',
    ],
  ],
  [
    1212,
    [
      'compare-note-positions.mjs',
      'consumers/notes.mts',
      'All modes checked with generated positions. Only oneCells has a custom position comparison',
    ],
  ],
  [
    1256,
    [
      'compare-table-examples.mjs',
      'consumers/tables.mts',
      'Creation, relocation, header and total edits checked. Invalid combinations remain stricter in ExcelTS',
    ],
  ],
  [
    1272,
    [
      'compare-table-appearance.mjs',
      'consumers/tables.mts',
      'Theme and flag edits checked. Test all four flags together and verify rendered appearance in Excel',
    ],
  ],
  [
    1285,
    [
      'compare-table-examples.mjs',
      'consumers/tables.mts',
      'Filter buttons, totals and column edits checked. Label and function precedence still differs',
    ],
  ],
  [
    1300,
    [
      'compare-table-totals.mjs',
      'consumers/tables.mts',
      'Ten functions and saved formulas checked. ExcelTS corrects the stdDev and var SUBTOTAL codes',
    ],
  ],
  [
    1517,
    [
      'compare-style-examples.mjs',
      'consumers/styles.mts',
      'Four font examples and inherited styles checked. Further combinations include accounting underlines and scheme',
    ],
  ],
  [
    1554,
    [
      'compare-style-examples.mjs',
      'consumers/styles.mts',
      'Eight examples include positive, negative and vertical rotation. Check boundary angles and reading order together',
    ],
  ],
  [
    1657,
    [
      'compare-decoration-examples.mjs',
      'consumers/decoration.mts',
      'Three pattern examples checked. Compare the remaining patterns with omitted foreground and background colors',
    ],
  ],
  [
    1692,
    [
      'compare-decoration-examples.mjs',
      'consumers/decoration.mts',
      'Angle and path examples checked. Verify boundary positions and visual interpolation in Excel',
    ],
  ],
  [
    1746,
    [
      'compare-style-components.mjs',
      'consumers/decoration.mts',
      'Both flags checked on styled and blank cells. Verify default and single-flag combinations',
    ],
  ],
  [
    1789,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'All eight listed rule types have model or formula checks. Rendered outcomes remain unverified',
    ],
  ],
  [
    1802,
    [
      'compare-conditional-edits.mjs',
      'consumers/outlines.mts',
      'Expression edits, priorities and reload checked. No formula evaluation',
    ],
  ],
  [
    1811,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'One and two operand numeric rules checked. Test additional operand types and boundary values',
    ],
  ],
  [
    1821,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Eight comparison operators checked through both writer modes and readers. No formula evaluation',
    ],
  ],
  [
    1831,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Defaults, bottom ranks and percentages checked. Boundary ranks and tie handling remain open',
    ],
  ],
  [
    1842,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Omitted, true and false options checked on reload. Display at the average still needs Excel',
    ],
  ],
  [
    1851,
    [
      'compare-color-scales.mjs',
      'consumers/outlines.mts',
      'Two through five stops checked. ExcelJS can lose formula thresholds on read',
    ],
  ],
  [
    1861,
    [
      'compare-icon-families.mjs',
      'consumers/outlines.mts',
      'Family names, reverse and showValue checked. ExcelJS streaming output omits three extension families',
    ],
  ],
  [
    1874,
    [
      'compare-bar-links.mjs',
      'consumers/outlines.mts',
      'Gradient and extension links checked. Compare all display and length options together in streaming output',
    ],
  ],
  [
    1892,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'Generated search formulas checked. Quoted and wildcard search text needs a separate comparison',
    ],
  ],
  [
    1902,
    [
      'compare-conditional-operators.mjs',
      'consumers/outlines.mts',
      'All five generated operator formulas checked. Actual matches on error and blank cells require Excel',
    ],
  ],
  [
    1912,
    [
      'compare-time-periods.mjs',
      'consumers/outlines.mts',
      'Two anchors and an explicit formula override checked. Local date boundaries remain untested',
    ],
  ],
  [
    1921,
    [
      'compare-time-periods.mjs',
      'consumers/outlines.mts',
      'All ten period formulas checked through both writer modes, both readers and a second save',
    ],
  ],
  [
    2052,
    [
      'compare-image-examples.mjs',
      'consumers/images.mts',
      'Omitted and explicit anchor modes checked in seven image examples. Verify movement and resizing in Excel',
    ],
  ],
  [
    2118,
    [
      'compare-protection-examples.mjs',
      'consumers/protection.mts',
      'All fifteen permission flags, defaults and removal checked. Permission enforcement needs desktop Excel',
    ],
  ],
  [
    2145,
    [
      'compare-ignore-nodes.mjs',
      'consumers/constructors.mts',
      'All 21 names checked separately with controls and re-export. Combinations still need review',
    ],
  ],
  [
    2198,
    [
      'compare-csv-examples.mjs',
      'consumers/csv.mts',
      'File, stream, date and mapper examples checked. Header objects and strict column handling differ',
    ],
  ],
  [
    2273,
    [
      'compare-csv-examples.mjs',
      'consumers/csv.mts',
      'File, buffer, sheet selection and mapping checked. Falsy formula results and quote punctuation differ',
    ],
  ],
  [
    2372,
    [
      'compare-writer-destinations.mjs',
      'consumers/writer.mts',
      'Six output selections checked, including a supplied stream and a fallback path. ZIP limits still apply',
    ],
  ],
  [
    2449,
    [
      'compare-reader-examples.mjs',
      'consumers/reader.mts',
      'File, stream and event APIs checked. Compare interacting cache and emit modes across archive orders',
    ],
  ],
  [
    2717,
    [
      'compare-formula-examples.mjs',
      'consumers/formulas.mts',
      'All three enum values checked. Nonformula cells return undefined in both libraries',
    ],
  ],
  [
    2794,
    [
      'compare-value-examples.mjs',
      'consumers/values.mts',
      'All seven names checked against literal error codes, worksheet XML and 16 workbook transfers',
    ],
  ],
]);
