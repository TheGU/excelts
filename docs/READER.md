# XLSX reader design

**Buffered document reader.** Input is copied into memory. File methods use Node streams. ZIP extraction needs native Web Streams and raw deflate support. The packed consumer runs on supported Node versions and in a browser-like VM and in an optional headless Chromium test. Broader browser coverage remains open.

The [document input adapter](../src/xlsx/reader/input.ts) accepts Base64 text only with an explicit `base64: true`. It also handles ASCII bytes from a buffer, stream or file. The encoded size counts against `maxInputBytes` before decoding. All valid characters occupy one byte. Decoding adds temporary storage proportional to that size. ZIP parsing, expansion limits, worksheet selection and cancellation share the original read budget. The streaming workbook reader still requires a binary workbook or a path.

[Standalone XML readers](COMPATIBILITY.md#standalone-xml-parts) accept uncompressed XML as text or UTF-8 byte chunks. A stream may alternate between these forms at character boundaries. Split UTF-16 pairs are valid across text chunks. A dangling surrogate or incomplete UTF-8 sequence fails with `XML`. The three byte limits apply to the encoded XML.

Streaming worksheets can return [hyperlink references](STREAMING.md#reader) covering a rectangle without expanding the referenced cells. Buffered document imports attach a link only when its source names one existing cell. Internal destinations can refer to ranges in either reader.

Buffered imports retain string, numeric, boolean, date, error and rich-text [hyperlink labels](COMPATIBILITY.md) and their tooltips. An explicitly blank source becomes an empty-string label, including an empty inline string container. The document reader looks up the source among cells already counted against the import limits. A [linked formula](../test/formula-hyperlinks.test.mjs) keeps its expression, group and result, and its label repeats the result. Without a cached result the label is empty. A link whose source cell is absent or whose target is empty is skipped. When two links name one cell, the first stays. To read the underlying cells and discard all worksheet links, use `ignoreNodes: ['hyperlinks']`.

## Preservation and errors

The importer follows internal package relationships and identifies each part by its relationship type and root element. Content-type declarations are optional. It opens what ExcelJS 4.4.0 opens and skips content the model cannot represent. An unsupported record does not affect the records next to it. There is no warning, so a saved copy can lose content that the source had.

These are skipped with their targets:

- Unknown relationships, workbook and worksheet sections and extension lists. `mc:AlternateContent` is read only in drawings, for its pictures.
- Chart and dialog sheets. They produce no worksheet but keep their tab position, which `localSheetId` counts.
- Charts, shapes, text boxes, group shapes and absolute anchors in drawings. A picture inside a group or `mc:AlternateContent` keeps the position of its anchor. As in ExcelJS, an anchor with several pictures keeps the last one.
- Form controls and malformed shapes in legacy VML drawings.
- Macros, external links, calculation chains, printer settings, custom XML, custom properties and digital signatures.
- Relationships to missing parts and targets that leave the package.

A missing theme, style, property or shared string part is accepted when nothing refers to it. These problems still fail the load: a missing workbook or worksheet part, a repeated relationship ID, a repeated sheet name or ID, a style or shared string index that does not exist, an invalid cell reference and a repeated cell. ExcelJS opens some of these files and loses data. Archive limits and integrity checks cover skipped parts too. [Acceptance tests](../test/reader-acceptance.test.mjs) cover each category in the document and streaming readers.

The importer supports transitional XLSX, shared and inline strings, rich-text runs, Excel error values, the documented scalar and formatted report subset, ordinary, shared and array formulas with optional caches, and inert external and [internal A1 and defined name hyperlinks](COMPATIBILITY.md#internal-workbook-links). Re-export reconstructs these features. Always save to a new file.

Workbook and worksheet range names retain optional comments and hidden flags. The standalone workbook reader exposes the same fields. A repeated workbook range name can combine disjoint references if the metadata matches. Records with inconsistent flags, conflicting comments or comments beyond 32,767 characters are skipped. Other attributes are ignored.

Worksheet-scoped range names resolve by tab position. A local name can point to one or more ranges on any tab in the workbook. Each range, scalar constant and named formula counts toward `maxDefinedRanges`. The reader skips duplicate local names within a scope, overlapping ranges in one definition, unknown range targets and invalid scope indexes. The first record wins. Print areas and titles become page settings. Several print area records for one sheet are joined in order. Other built-in names, including `_FilterDatabase`, are not exposed.

Named formulas accept up to 8,192 UTF-16 code units without a leading equals sign. The scanner recognizes function calls, grouping, arithmetic, comparisons, concatenation, percentages, numeric and quoted text operands, names, A1 cells and ranges and whole rows and columns. It checks structure and address bounds without resolving formula dependencies or checking function semantics. Explicit table references such as `Sales[Net, USD]` and `SUM(Sales[[#Data],[Net, USD]])` may stand alone or appear in expressions. The reader checks the selector syntax without looking up the table or its columns. External workbook references, implicit table selectors, array literals and omitted function arguments fall outside this subset. Names that use them are skipped. ExcelTS never evaluates expressions. A spreadsheet application may evaluate formulas when opening the output.

Defined constants accept decimal numbers with an optional exponent, TRUE and FALSE, and double-quoted text with doubled inner quotes. Numeric values use JavaScript number precision. Text and comments must fit the 32,767-character limit. The reader skips numbers that overflow or underflow to zero, longer text and a constant that repeats a name in the same scope.

- Encrypted workbooks, unknown cell types, unknown formula kinds and cell values that do not match their type fail the load. A what-if data table keeps the value it computed without its inputs.
- XML line endings are normalized to LF. Literal tabs and line breaks in attributes become spaces. Character references such as `&#13;` and the `_x000D_` escape keep their character.
- Shared and inline strings accept [phonetic guides](../test/phonetic-strings.test.mjs) after the base text or rich runs. The parser checks the structure of each guide and counts its text and elements against the XML limits. It discards the pronunciation and optional display settings. It does not resolve the guide font or interpret the pronunciation.
- Some producer metadata is accepted but discarded. Examples include custom document properties, unrecognized theme extensions, additional workbook and sheet view details, unsupported print settings, calculation settings beyond fullCalcOnLoad, extensions, unreferenced parts and unsupported style attributes. There is no byte-preservation guarantee.
- A [data bar extension](../test/compare-bar-links.mjs) with an empty `<x14:id/>` is accepted. The marker consumes no extension record. A nonempty ID adds the matching detail record on the same sheet and range. When the ID is broken, missing or repeated, the reader keeps the standard bar and skips the extension record.
- `XlsxReadError` exposes a category of `ARCHIVE`, `XML`, `PACKAGE`, `DATA`, `UNSUPPORTED`, `ABORTED` or `LIMIT`. Limit errors name the limit. Parser errors omit source text and private paths. File and stream errors from the caller’s environment propagate separately. Invalid options throw a RangeError.
- [Document and standalone XML reads](../test/streams.test.mjs) stop waiting for a pending chunk when the time budget expires or the signal aborts. A failed read destroys a Node readable or cancels a web stream and releases its reader lock. Other iterators receive a best-effort return call and can retain resources if they ignore it. Synchronous code is still cooperative and cannot be interrupted in the middle of a parser call. Limits bound specific quantities, with additional memory for decoders, staged models, parser internals, and output buffers. Isolate work in a resource-limited worker or process for hostile input. No independent security audit has been completed.

## Scope and trust boundary

Treat every input byte as untrusted, including filenames, lengths, encoding, cell references, style indices, hyperlink targets, cached results and relationships. The reader stages an isolated workbook and replaces the caller’s state after validation. A failed or cancelled read must leave the prior workbook usable. Start with ordinary, unencrypted XLSX files using stored or deflated entries.

| Risk                              | Required behavior                                                                                                                                                                                                | Small local acceptance test                                                                                                                  |
| --------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------- |
| Excessive work or memory          | Validate limits before each allocation or append. Count actual decompressed bytes, XML tokens and model objects across the whole read. Stop and release resources on first failure.                              | Override each budget with a tiny value and exercise below, at and one over its boundary.                                                     |
| Corrupt or ambiguous ZIP          | Validate complete directory and entry boundaries, declared sizes, actual size and CRC. Reject ambiguous names, duplicates, overlaps, unsupported compression, encrypted entries and unsupported ZIP64.           | Use tiny archives with missing footer, inconsistent metadata, repeated part or incorrect CRC.                                                |
| Unexpected I/O                    | Never extract to disk, follow external relationships, load entities or evaluate formulas. Resolve internal targets relative to their source part within the package. Preserve external hyperlinks as inert data. | Check ordinary relative targets and an external hyperlink with network and file adapters disabled. Never follow targets leaving the package. |
| XML and graph complexity          | Require valid encoding and namespaces. Reject DTDs, entity declarations and malformed documents. Bound element depth, attributes, text and relationship traversal. Track visited parts.                          | Exercise small invalid or deeply nested fixtures under low test limits.                                                                      |
| Incorrect references or data loss | Check indices and types before use. Preserve sparse coordinates without allocating gaps. Document every known data-loss risk on editing.                                                                         | Round-trip a small M1 report, the M2 orders example and a sparse sheet. Reject a missing style, string or required part.                     |
| Accidental disclosure             | Typed errors identify the category and any exceeded limit. Never include full cell data, private paths or external URL queries in error messages.                                                                | Verify a synthetic private marker cannot appear in the error text.                                                                           |

## Default budgets

Override individual fields via `options.limits`. See the [budget definitions](../src/xlsx/reader/budget.ts) for exact field names. All counts are workbook-wide unless stated otherwise.

| Resource                                               |                                                    Proposed initial ceiling |
| ------------------------------------------------------ | --------------------------------------------------------------------------: |
| Compressed input                                       |                                                                      16 MiB |
| Archive entries                                        |                                                                       1,024 |
| Expanded bytes                                         |                                              16 MiB per entry, 64 MiB total |
| XML nesting and attributes                             |                                        64 levels, 64 attributes per element |
| XML elements                                           |                                                                   2,000,000 |
| Relationships                                          |                                                                      10,000 |
| Worksheets                                             |                                                                         128 |
| Row elements and column handles                        |                                                         250,000 and 100,000 |
| Opening tag length                                     |                    65,536 UTF-16 units, checked at chunk and tag boundaries |
| Cell elements                                          |                                                                     250,000 |
| Shared string entries                                  |                                                                     100,000 |
| Decoded text                                           |                 32,767 UTF-16 units per cell, 8 million across the workbook |
| Defined ranges including print settings                |                                                                      10,000 |
| Validation ranges                                      |                                                                      10,000 |
| Conditional rules and ranges including x14             |                                                              10,000 of each |
| Formats, column style copies and gradient stops        |                                                                      10,000 |
| Workbook theme                                         |                                                                       1 MiB |
| Workbook images, total media bytes and drawing anchors |                               1,024 images, 16 MiB total and 10,000 anchors |
| Notes and VML note shapes                              |                                                              10,000 of each |
| Tables                                                 |                                                                       1,024 |
| Cells covered by table rectangles                      |                                                                     250,000 |
| Merged ranges                                          |                                                                      10,000 |
| Time                                                   | 10 seconds of elapsed work, with cancellation checks between bounded chunks |

`maxRows` and `maxCols` are separate options next to `limits`, as in ExcelJS. They count row records in each worksheet and cell records in each row. The read stops at the first excess record with `Max row count (10) exceeded` or `Max column count (15) exceeded`. There is no default. The byte limits still apply and can stop a very large workbook first.

A callback that runs after an unbounded allocation cannot enforce a memory limit. Measure peak resident memory on each prototype. A synchronous parser can also delay cancellation. Use a terminable worker for a hard deadline if the adapter cannot yield in bounded steps.

## Local adapter selection, 2026-12-14

The isolated npm audit reported no known advisories for the candidates on the test date. The maintenance dates below refer to npm metadata. They do not certify security.

- **@zip.js/zip.js 2.27.0** (BSD-3-Clause, December 2026) rejected missing footers and wrong CRCs in both stored and deflated samples. fflate 0.8.4 streaming returned the five bytes in all four corrupt cases. Select the native zip.js core reader with strict directory validation, signature and overlap checks, web workers disabled and a bounded writable sink. Its minified reader imports measured 134.8 KiB with esbuild 0.25.12. Load the reader lazily. Keep fflate for the existing deterministic writer.
- **sax 1.6.1** (BlueOak-1.0.0, July 2026) and saxes 6.0.0 (ISC, May 2022) handled namespaces, rejected mismatched tags and stopped at the throwing DTD and cancellation callbacks. With 4 KiB input chunks, sax emitted an 80 KiB text node in two parts of 69,632 and 12,288 characters. saxes emitted one 81,920-character token. Select sax in strict namespace and XML entity mode for earlier text delivery and more recent maintenance. The isolated minified bundles measured 21.6 and 27.5 KiB respectively. Bound input size and decoded output independently of the parser's internal buffers.
- Reproduce with `npm install --prefix "$prefix" --ignore-scripts @zip.js/zip.js@2.27.0 sax@1.6.1 saxes@6.0.0` in a separate directory, then run `node test/probes/zip.mjs "$prefix"` and `node test/probes/xml.mjs "$prefix"`. The ZIP probe checks a two-byte budget and cancellation before extraction. It does not measure hard memory ceilings or mid-inflate termination.

## Embedded pictures

PNG, GIF and JPEG data in xl/media are treated as opaque bytes. The reader enforces `maxImages`, `maxImageBytes` and `maxImageAnchors` alongside archive and XML limits. It does not decode pixels or validate image contents. External image relationships are skipped. Imported bytes are never interpreted as local filenames. See [placement limits](COMPATIBILITY.md#images).

## Selective worksheet import

`ignoreNodes` accepts a list of exact, case-sensitive top-level worksheet section names. The list is snapshotted for each load, read or readFile. Unrecognized names have no effect. It covers sheetPr, dimension, sheetViews, sheetFormatPr, cols, sheetData, autoFilter, mergeCells, rowBreaks, hyperlinks, pageMargins, dataValidations, pageSetup, headerFooter, printOptions, picture, drawing, sheetProtection, tableParts, conditionalFormatting and extLst. Skipping a section discards its original settings. On export, both libraries rebuild dimensions, sheet data, sheet format defaults and data bar extensions from the remaining model. ExcelTS also writes default margins and page setup. Save to a new file.

Each table column that references a differential format consumes one additional `maxStyles` unit plus one per copied gradient stop. The reader checks the table rectangle against `maxTableCells` before expanding its column formats. `dataDxfId` takes precedence over the ExcelJS `dxfId`. A column whose reference has no record is read without a style.

Worksheet AutoFilter value lists, blank selection and button flags are supported. Column indexes start at zero relative to the range. Out-of-range indexes and repeated records for a column are skipped. List items count toward XML text and element limits even when skipped. Ignoring `autoFilter` skips the range, criteria and associated filter mode. Ignoring only `sheetPr` skips the mode but keeps the list. Hidden rows are stored separately. Table value lists use the same parser and stay attached to their columns. Custom filters accept one or two comparisons with optional AND, defaulting to OR. An omitted operator means equality. The reader preserves text operands. It skips the criteria of a column with unknown operators, a mix of lists and comparisons, or more than two predicates. List filters can also contain calendar date groups. The reader validates the calendar name, the grouping unit and the numeric bounds of each component. It requires every field through the grouping unit and retains any extra valid fields. It does not convert between calendars or check whether a given day exists in the selected month. Worksheet AutoFilter sorts accept one to 64 ordered value keys, including an optional custom list. The sort range must lie inside the filter. Each key must be a single column within the sort range or a single row for a horizontal sort. Missing directions and explicit false flags stay distinct. Color and icon criteria are skipped. Table sorts and independent worksheet sorts are outside this support.

Ignoring sheetData skips cell values, row properties and attached notes and links. Other sections such as merges, table definitions and workbook names are independent. Ignoring drawing or picture skips placement while workbook media remains available. Ignoring conditionalFormatting drops both standard and extended rules. ExcelJS 4.4.0 can retain extended rules in this case. Ignoring only extLst keeps standard fallback rules.

The [paired comparison](../test/compare-ignore-nodes.mjs) extracts all 21 names from the pinned README and verifies that the [input](../test/selection-fixture.mjs) contains each top-level section. It checks worksheet values, exported XML and reloaded values for each individual omission and a control in each library. ExcelJS loses the manual row break even without a selection. ExcelTS preserves it unless explicitly omitted. When skipping sheet data leaves a blank C1:D1 merge, both public extents start at D1 while the serialized dimension covers C1:D1. Both libraries recompute dimensions even when the dimension tag is ignored. [Independent checks](../test/selection-readback.py) inspect seven re-exports with XML and openpyxl.

The [selection checks](../test/ignore-nodes.test.mjs) exercise whole operations and rollback. The parser still validates the XML structure and counts physical rows, cells, rules and XML resources. Package, relationship, media and shared string processing still runs. Excluded data bypasses semantic decoding and the associated model allocation limits. Selection is not a security boundary.

## Workbook themes

[Theme tests](../test/themes.test.mjs) cover a single standalone DrawingML theme, exposed as `workbook.model.themes.theme1`. ExcelTS checks the package content type, XML structure, namespace and presence of the color, font and formatting schemes. It rebuilds the theme with normalized namespace declarations. In the root extension list, it keeps a single Office 2012 `themeFamily` record with a name and two brace-delimited GUIDs. It discards other extension records and attributes, including relationship references. A malformed or ambiguous family record leaves the base theme intact. The theme byte limit applies to both input and rebuilt XML. Themes that are malformed or use unsupported namespaces outside extension lists are skipped. These checks do not validate every DrawingML style against the schema.

The default `maxThemeBytes` limit is 1 MiB for both the source and the rebuilt theme. Model assignment uses the default limits. Document exports include a default Office theme when there is no custom theme. Calling `workbook.clearThemes()` removes the custom theme from the model and restores Office defaults on the next document export. Color references remain in styles. This also lets ExcelJS re-export a new ExcelTS document with a valid theme relationship. The [streaming writer](STREAMING.md) keeps its explicit option to omit the theme. Both ExcelJS and openpyxl verified edited theme colors.
