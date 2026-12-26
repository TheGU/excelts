# Public declaration gaps

Generated from ExcelJS 4.4.0 and the built ExcelTS declarations. This report compares exported names and public member names, including inherited interface members and properties common to type alias alternatives. The callable member section checks argument counts across overloads. The value checks compare enum constants and finite string literals. Full signature assignability, runtime exports and behavior require separate checks. An absent type may have a partial inline equivalent. See [workflow coverage](FEATURES.md).

Of 132 upstream exported names including nested namespaces, 0 are absent by name. The scan found missing members in 0 matching declarations.

## Missing exported names

No missing exported names detected.

## Missing members of matching declarations

No missing member names detected.

## Declaration values

Checked 44 constants in 7 enums. Found 0 missing or changed values. This includes the ExcelJS const enum `PaperSize`. The [runtime comparison](../test/compare.mjs) checks the six enum objects present in the Node package separately.

Checked 10 exported aliases and 63 properties whose non-null types consist entirely of string literals. Found 0 literals that cannot be assigned to the corresponding ExcelTS types. This includes read-only properties and inherited members. It does not prove the direction of assignments in consumer code or validate runtime inputs.

- `CellIsOperators` also accepts greaterThanOrEqual, lessThanOrEqual, notBetween, notEqual.
- `ContainsTextOperators` also accepts beginsWith, endsWith, notContainsText.
- `DataValidation.type` also accepts any, time.
- `CellIsRuleType.operator` also accepts greaterThanOrEqual, lessThanOrEqual, notBetween, notEqual.
- `IconSetRuleType.iconSet` also accepts 3TrafficLights.
- `ContainsTextRuleType.operator` also accepts beginsWith, endsWith, notContainsText.
- `ConditionalFormattingRule.type` also accepts duplicateValues, uniqueValues.

## Callable member checks

Checked 774 callable members across declarations, including inherited methods and callable properties. Found 2 matching names where ExcelTS accepts fewer argument counts or exposes a property. Counts combine overloads and treat a rest parameter as unbounded. A property has no call signature. The check excludes constructors, static methods and symbol keys. It does not compare parameter or return types, or establish runtime compatibility.

- `stream.xlsx.WorksheetReader.columns` accepts 0 arguments in ExcelJS. ExcelTS exposes a property.
- `stream.xlsx.WorksheetReader.dimensions` accepts 0 arguments in ExcelJS. ExcelTS exposes a property.

## Declared methods on live instances

The [Node samples](../test/runtime-samples.mjs) cover completed writers and readers as well as document objects. Each row counts named call signatures on the corresponding ExcelJS declaration, once per member. WorksheetWriter uses the Worksheet declaration returned by the streaming writer. Instance and prototype descriptors are checked without invoking getters. A method count measures presence only. An accessor can return a callable value. Constructors, symbol keys and types without a sample are outside this check.

| Sample          | Declared | ExcelJS methods | ExcelTS methods |
| --------------- | -------: | --------------: | --------------: |
| Workbook        |        8 |               8 |               8 |
| Worksheet       |       38 |              37 |              38 |
| Row             |        8 |               8 |               8 |
| Cell            |       12 |              11 |              12 |
| Column          |        3 |               3 |               3 |
| Table           |        6 |               6 |               6 |
| Xlsx            |        6 |               6 |               6 |
| Csv             |        6 |               6 |               6 |
| DefinedNames    |       10 |              10 |              10 |
| CellMatrix      |       14 |              14 |              14 |
| Range           |        8 |               8 |               8 |
| WorkbookWriter  |       18 |              14 |              18 |
| WorksheetWriter |       38 |              20 |              38 |
| WorkbookReader  |       10 |               2 |              10 |
| WorksheetReader |        5 |               3 |               3 |
| Total           |      190 |             156 |             188 |

Of the 156 methods present in ExcelJS, 0 lack a corresponding method in ExcelTS. The [reader comparison](../test/compare-reader-surface.mjs) checks the inherited workbook operations and the two worksheet accessors before or after reading a populated workbook. These counts exclude declaration-only types and members without matching samples.

The following members lack an ordinary method descriptor in at least one sample.

- `Worksheet.commit` · ExcelJS absent · ExcelTS method
- `Cell.release` · ExcelJS absent · ExcelTS method
- `WorkbookWriter.removeWorksheetEx` · ExcelJS absent · ExcelTS method
- `WorkbookWriter.removeWorksheet` · ExcelJS absent · ExcelTS method
- `WorkbookWriter.eachSheet` · ExcelJS absent · ExcelTS method
- `WorkbookWriter.clearThemes` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.spliceColumns` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.findRows` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.spliceRows` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.addRows` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.insertRow` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.insertRows` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.duplicateRow` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.getRows` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.getSheetValues` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.mergeCellsWithoutStyle` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.unMergeCells` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.fillFormula` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.addImage` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.getImages` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.addTable` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.getTable` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.removeTable` · ExcelJS absent · ExcelTS method
- `WorksheetWriter.getTables` · ExcelJS absent · ExcelTS method
- `WorkbookReader.addWorksheet` · ExcelJS absent · ExcelTS method
- `WorkbookReader.removeWorksheetEx` · ExcelJS absent · ExcelTS method
- `WorkbookReader.removeWorksheet` · ExcelJS absent · ExcelTS method
- `WorkbookReader.getWorksheet` · ExcelJS absent · ExcelTS method
- `WorkbookReader.eachSheet` · ExcelJS absent · ExcelTS method
- `WorkbookReader.clearThemes` · ExcelJS absent · ExcelTS method
- `WorkbookReader.addImage` · ExcelJS absent · ExcelTS method
- `WorkbookReader.getImage` · ExcelJS absent · ExcelTS method
- `WorksheetReader.dimensions` · ExcelJS accessor · ExcelTS accessor
- `WorksheetReader.columns` · ExcelJS accessor · ExcelTS accessor

## Constructors, namespace functions and asynchronous iterators

Checked 8 additional call signatures by argument count. Found 0 with uncovered counts. The [consumer fixture](../test/consumers/constructors.mts) checks representative typed calls. ExcelJS declares Anchor but omits it from the Node exports.

- `new Anchor` accepts 0–1 in ExcelJS and 0–2 in ExcelTS.
- `new Workbook` accepts 0 in ExcelJS and 0 in ExcelTS.
- `config.setValue` accepts 2 in ExcelJS and 2 in ExcelTS.
- `new stream.xlsx.WorkbookWriter` accepts 1 in ExcelJS and 0–1 in ExcelTS.
- `new stream.xlsx.WorkbookReader` accepts 2 in ExcelJS and 1–2 in ExcelTS.
- `stream.xlsx.WorkbookReader[Symbol.asyncIterator]` accepts 0 in ExcelJS and 0 in ExcelTS.
- `new stream.xlsx.WorksheetReader` accepts 1 in ExcelJS and 1 in ExcelTS.
- `stream.xlsx.WorksheetReader[Symbol.asyncIterator]` accepts 0 in ExcelJS and 0 in ExcelTS.

## Primitive call probes

The [strict call probes](../test/primitive-calls.mjs) compiled 154 calls against ExcelJS. ExcelTS rejected 0 of those calls. The probes inspect Workbook, Worksheet, Row, Column, Cell, Range, DefinedNames, CellMatrix, Anchor, IAnchor, Table, TableColumn, Xlsx, Csv, the two streaming readers and the streaming workbook writer. ModelContainer has no upstream declaration. They use fixed argument lists of strings, numbers, booleans, optional undefined and unions, including calls that omit optional parameters. They exclude zero-argument, generic and rest signatures and do not check return types.

The [forwarding comparison](../test/compare-cell-forwarding.mjs) checks the optional column in document and streaming worksheets. Both runtimes throw for a numeric row without a column. ExcelTS types that specific call as never. A union of an address and a row number can be forwarded with an optional column.

## Declared argument lists

The [forwarding probes](../test/primitive-calls.mjs) found 191 call signatures declared in the ExcelJS entry on the same 17 owners, including inherited members and individual overloads. They compiled 228 distinct calls against ExcelJS, of which ExcelTS rejected 5. Each call forwards the full declared parameter types and omits optional trailing arguments one at a time. Named library types resolve separately for each library. These calls overlap other probes. They do not check the return type or guarantee that a value built with one library works with the other.

Of these calls, 13 contain an explicit any in the generated arguments. They give limited evidence about the accepted inputs. Each of Range.decode, Worksheet.mergeCells, Worksheet.mergeCellsWithoutStyle and Worksheet.unMergeCells contributes ten overloads and twelve calls. See the [range fixture](../test/consumers/cells.mts) and [runtime comparison](../test/compare-merge-corners.mjs).

| Owner                       | Signatures | Tested | Calls | Rejected |
| --------------------------- | ---------: | -----: | ----: | -------: |
| Workbook                    |          8 |      8 |    11 |        0 |
| Worksheet                   |         66 |     64 |    76 |        1 |
| Row                         |          9 |      8 |    10 |        0 |
| Column                      |          4 |      4 |     4 |        0 |
| Cell                        |         12 |     12 |    13 |        0 |
| Range                       |         17 |     17 |    19 |        0 |
| DefinedNames                |         10 |     10 |    12 |        1 |
| CellMatrix                  |         14 |     13 |    13 |        1 |
| Anchor                      |          0 |      0 |     0 |        0 |
| IAnchor                     |          0 |      0 |     0 |        0 |
| Table                       |          6 |      6 |     7 |        0 |
| TableColumn                 |          0 |      0 |     0 |        0 |
| Xlsx                        |          6 |      6 |    12 |        0 |
| Csv                         |          6 |      6 |    12 |        0 |
| stream.xlsx.WorkbookReader  |         10 |     10 |    13 |        0 |
| stream.xlsx.WorkbookWriter  |         18 |     18 |    21 |        0 |
| stream.xlsx.WorksheetReader |          5 |      5 |     5 |        2 |
| Total                       |        191 |    187 |   228 |        5 |

Generic and rest signatures are excluded from this count of tested signatures. Separate probes cover the rest parameters and a callback for CellMatrix.map.

- `Row.splice` · rest
- `Worksheet.spliceColumns` · rest
- `Worksheet.spliceRows` · rest
- `CellMatrix.map` · generic

The following calls failed against ExcelTS. The Node stream parameter in the declaration is printed as the module import by TypeScript.

- `Worksheet.eachColumnKey((col: API.Column, index: number) => void)` (TS2345)
- `CellMatrix.forEach((cell: API.Cell) => void)` (TS2345)
- `DefinedNames.forEach((name: string, cell: API.Cell) => void)` (TS2345)
- `stream.xlsx.WorksheetReader.dimensions()` (TS2349)
- `stream.xlsx.WorksheetReader.columns()` (TS2349)

## Rest parameter calls

The upstream declaration contains three rest parameters. Compiled 18 calls assigning the result to void across Row.splice, Worksheet.spliceRows and Worksheet.spliceColumns. ExcelTS rejected 0. Each method is tested with no insertion, a typed insertion, a mixed tuple, a CellValue spread, a spread with undefined entries and a spread of unknown values.

The [runtime comparison](../test/compare-splice-arguments.mjs) checks mixed values and deletions. The [shared fixture](../test/consumers/inserts.mts) demonstrates typed and dynamic spreads.

## Dynamic array inputs

Compiled 10 assignments and calls with unknown array elements against ExcelJS. ExcelTS rejected 0. The probes cover worksheet appends and inserts, table creation and table row and column edits. The worksheet batch methods each receive both `unknown[]` and `unknown[][]`.

The [array comparison](../test/compare-array-inputs.mjs) checks worksheet and table imports through both document readers and second saves.

## Column definition resets

Compiled 6 assignments to Column.defn against ExcelJS. ExcelTS rejected 0. The probes cover null, undefined, false, zero, an empty string and an empty definition object.

The [reset comparison](../test/compare-column-resets.mjs) checks key bindings, visibility and data from object rows through both writers and readers.

## Caller-owned matrix rows

Compiled 4 calls to CellMatrix.findRowCell against ExcelJS. ExcelTS rejected 0. The probes cover unknown arrays with either literal flag or a boolean variable and a string array with creation disabled.

The [matrix array comparison](../test/compare-matrix-arrays.mjs) checks local entries alongside registered names through both readers and second saves.

## Keyed row inputs

Compiled 12 append and insert calls with keyed rows against ExcelJS. ExcelTS rejected 0. The probes use an Item interface with no index signature, a record of unknown values and batches mixing these objects with arrays. They include readonly and optional fields.

The [keyed row comparison](../test/compare-keyed-inputs.mjs) checks column mappings and row order through both document readers and second saves.

## Conditional formatting filters

Compiled 6 calls to removeConditionalFormatting against ExcelJS. ExcelTS rejected 0. These calls check an index, null, undefined, a three-argument predicate and predicates returning numbers and strings.

The [filter comparison](../test/compare-conditional-filters.mjs) checks retained groups and worksheet changes in both writing modes.

## Explicit callback assignments

Compiled 12 calls with [explicit callback types](../test/primitive-calls.mjs) against ExcelJS. ExcelTS rejected 4. The probes cover worksheet and column keys, row and cell iteration with and without options, formula fills, matrix walks and defined names. Each API type resolves against the library being tested. These samples are separate from the primitive calls and do not cover every callback signature.

- `Worksheet.eachColumnKey((column: API.Column, index: number) => void)` (TS2345)
- `CellMatrix.forEach((cell: API.Cell) => void)` (TS2345)
- `CellMatrix.map((cell: API.Cell) => string)` (TS2345)
- `DefinedNames.forEach((name: string, cell: API.Cell) => void)` (TS2345)

The [column key comparison](../test/compare-column-keys.mjs) checks string keys and deletion during a walk. The [callback comparison](../test/compare-callbacks.mjs) checks worksheet and cell iteration, formula coordinates and the address records passed by both runtimes. ExcelJS declares a numeric key and full cells for name and matrix callbacks.

## Scalar return assignments

Checked 7 calls without arguments that return scalar values. Found 3 differences when assigning each result to the type expected by ExcelJS consumers. The same owner list applies. The type after the arrow is the ExcelJS declaration.

- `Worksheet.getBackgroundImageId() → string`
- `stream.xlsx.WorksheetReader.dimensions() → number`
- `stream.xlsx.WorksheetReader.columns() → number`

See the paired [background tests](COMPATIBILITY.md#images) and [reader getter notes](COMPATIBILITY.md#typescript-migration-fixtures). These three ExcelTS types follow the observed Node runtime.

## Additional return assignments

Compiled 108 additional return assignments on the same 17 owners with zero arguments, sampled primitive arguments or a sheet-qualified location for DefinedNames.addEx. Of the 108 calls accepted by ExcelTS, 13 fail when assigned to the destination type shown below. API names resolve against each package separately.

The following counts describe exclusions within the sampled calls. Calls requiring other arguments remain untested. Overloads are included only when all their signatures share a return type.

- 92 calls with void, any or unknown
- 7 calls with an existing scalar return check
- 1 call with an external type

The following result assignments failed after a successful call check. Widening the destination with undefined resolves 5 of these assignments.

- `Worksheet.getColumnKey(string) → API.Column` (TS2322) · accepts undefined
- `Worksheet.getTable(string) → API.Table` (TS2322) · accepts undefined
- `CellMatrix.getCell(string) → API.Cell` (TS2740)
- `CellMatrix.findCell(string) → API.Cell | undefined` (TS2322)
- `CellMatrix.findCellAt(string, number, number) → API.Cell | undefined` (TS2322)
- `CellMatrix.getCellAt(string, number, number) → API.Cell` (TS2740)
- `Workbook.getImage(number) → API.Image` (TS2322) · accepts undefined
- `Table.getColumn(number) → Required<API.TableColumnProperties>` (TS2322)
- `stream.xlsx.WorkbookWriter.getImage(number) → API.Image` (TS2322) · accepts undefined
- `stream.xlsx.WorkbookReader.getImage(number) → API.Image` (TS2322) · accepts undefined
- `DefinedNames.addEx(API.Location & { sheetName: string }, string) → API.Cell` (TS2322)
- `Worksheet.getImages() → { type: "image"; imageId: string; range: API.ImageRange; }[]` (TS2322)
- `Worksheet.getTables() → [API.Table, void][]` (TS2322)

The [paired runtime checks](../test/compare-return-records.mjs) cover the failed destinations. Both libraries return tables directly, use numeric image IDs and produce named address records. Some lookups can return undefined. The ExcelJS streaming reader lacks the getImage method inherited in its declarations. See [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).

## Scalar property reads

Checked 107 scalar property reads on the same 17 types. Found 41 incompatible assignments to the ExcelJS type shown after the arrow. The probes include string and numeric literals, booleans, null, undefined and unions of these types. They exclude enum members, object types and writes. Each assignment must first compile against ExcelJS.

- `Cell.hyperlink → string` in ExcelJS, `string | undefined` in ExcelTS
- `Cell.name → string` in ExcelJS, `string | undefined` in ExcelTS
- `Cell.formula → string` in ExcelJS, `string | undefined` in ExcelTS
- `Cell.numFmt → string` in ExcelJS, `string | undefined` in ExcelTS
- `Cell.col → string` in ExcelJS, `number` in ExcelTS
- `Cell.row → string` in ExcelJS, `number` in ExcelTS
- `Row.dimensions → number` in ExcelJS, `{ min: number; max: number; } | null` in ExcelTS
- `Row.height → number` in ExcelJS, `number | undefined` in ExcelTS
- `Row.numFmt → string` in ExcelJS, `string | undefined` in ExcelTS
- `Range.sheetName → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.category → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.company → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.creator → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.description → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.keywords → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.lastModifiedBy → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.manager → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.subject → string` in ExcelJS, `string | undefined` in ExcelTS
- `Workbook.title → string` in ExcelJS, `string | undefined` in ExcelTS
- `TableColumn.filterButton → boolean` in ExcelJS, `boolean | undefined` in ExcelTS
- `TableColumn.totalsRowLabel → string` in ExcelJS, `string | undefined` in ExcelTS
- `TableColumn.totalsRowFunction → "none" | "custom" | "min" | "max" | "average" | "countNums" | "count" | "stdDev" | "var" | "sum"` in ExcelJS, `"none" | "custom" | "min" | "max" | "average" | "countNums" | "count" | "stdDev" | "var" | "sum" | undefined` in ExcelTS
- `TableColumn.totalsRowFormula → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.category → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.company → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.creator → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.description → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.keywords → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.lastModifiedBy → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.manager → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.subject → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookWriter.title → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.category → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.company → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.creator → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.description → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.keywords → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.lastModifiedBy → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.manager → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.subject → string` in ExcelJS, `string | undefined` in ExcelTS
- `stream.xlsx.WorkbookReader.title → string` in ExcelJS, `string | undefined` in ExcelTS

The [paired probe](../test/compare-scalar-reads.mjs) covers the same members on fresh and edited objects and checks XLSX transfers. See the [consumer fixture](../test/consumers/scalars.mts) and [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).

## Scalar property writes

The same 107 property types were used as assignment inputs. TypeScript identified 26 read-only ExcelJS properties. Of the remaining 81 assignments accepted by ExcelJS, ExcelTS rejected 13. Each check supplies the entire declared read type, including undefined for optional fields under the default strict settings. Setter-only alternatives, object values and enum types are outside this check.

- `Cell.address ← string` in ExcelJS, read-only in ExcelTS
- `Cell.col ← string` in ExcelJS, read-only in ExcelTS
- `Cell.row ← string` in ExcelJS, read-only in ExcelTS
- `Cell.$col$row ← string` in ExcelJS, read-only in ExcelTS
- `Range.tl ← string` in ExcelJS, read-only in ExcelTS
- `Range.$t$l ← string` in ExcelJS, read-only in ExcelTS
- `Range.br ← string` in ExcelJS, read-only in ExcelTS
- `Range.$b$r ← string` in ExcelJS, read-only in ExcelTS
- `Range.range ← string` in ExcelJS, read-only in ExcelTS
- `Range.$range ← string` in ExcelJS, read-only in ExcelTS
- `Range.shortRange ← string` in ExcelJS, read-only in ExcelTS
- `Range.$shortRange ← string` in ExcelJS, read-only in ExcelTS
- `Range.count ← number` in ExcelJS, read-only in ExcelTS

The [image anchor comparison](../test/compare-anchor-edits.mjs) checks coordinate edits on image placements. The [paired runtime probe](../test/compare.mjs) checks strict-mode writes to computed addresses and range properties, optional cell labels and clearing outlines. See [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).

## Additional record assignments

Checked 320 scalar reads and 319 writable fields on 74 additional types. ExcelTS rejected 143 reads that compile against ExcelJS. All 319 writes passed.

These probes cover configuration records, public models and other declarations outside the 17 runtime owners above. They include fields declared in the ExcelJS entry file, including inherited ExcelJS fields, and skip incidental members of built-in types. Each read assigns the property to its ExcelJS scalar type. Each write assigns the complete ExcelJS scalar type to the property. Related types can expose the same field. Counts describe compiler checks and do not establish runtime behavior or the number of missing features.

- `AboveAverageRuleType` · 3 reads, 3 writes. Read gaps affect `aboveAverage`, `priority`.
- `AddWorksheetOptions` · 1 read, 1 write. Read gaps affect `state`.
- `Address` · 5 reads, 5 writes. Read gaps affect `col`, `row`.
- `Alignment` · 7 reads, 7 writes. Read gaps affect `horizontal`, `indent`, `readingOrder`, `shrinkToFit`, `textRotation`, `vertical`, `wrapText`.
- `Border` · 1 read, 1 write. Read gaps affect `style`.
- `BorderDiagonal` · 3 reads, 3 writes. Read gaps affect `down`, `style`, `up`.
- `CalculationProperties` · 1 read, 1 write. All passed.
- `CellErrorValue` · 1 read, 1 write. All passed.
- `CellFormulaValue` · 2 reads, 2 writes. All passed.
- `CellHyperlinkValue` · 3 reads, 3 writes. All passed.
- `CellIsRuleType` · 3 reads, 3 writes. Read gaps affect `operator`, `priority`.
- `CellModel` · 5 reads, 5 writes. Read gaps affect `master`, `text`.
- `CellSharedFormulaValue` · 3 reads, 2 writes. All passed.
- `Color` · 2 reads, 2 writes. Read gaps affect `argb`, `theme`.
- `ColorScaleRuleType` · 2 reads, 2 writes. Read gaps affect `priority`.
- `Comment` · 1 read, 1 write. All passed.
- `CommentMargins` · 1 read, 1 write. All passed.
- `CommentProtection` · 2 reads, 2 writes. All passed.
- `ConditionalFormattingBaseRule` · 1 read, 1 write. Read gaps affect `priority`.
- `ConditionalFormattingOptions` · 1 read, 1 write. All passed.
- `ConditionalFormattingRule` · 2 reads, 2 writes. Read gaps affect `priority`, `type`.
- `ContainsTextRuleType` · 4 reads, 4 writes. Read gaps affect `operator`, `priority`.
- `CsvReadOptions` · 1 read, 1 write. Read gaps affect `sheetName`.
- `CsvWriteOptions` · 6 reads, 6 writes. Read gaps affect `dateFormat`, `dateUTC`, `encoding`, `includeEmptyRows`, `sheetId`, `sheetName`.
- `Cvfo` · 2 reads, 2 writes. Read gaps affect `value`.
- `DataBarRuleType` · 11 reads, 11 writes. Read gaps affect `priority`.
- `DataValidation` · 10 reads, 10 writes. Read gaps affect `type`.
- `DefinedNamesRanges` · 1 read, 1 write. All passed.
- `ExpressionRuleType` · 2 reads, 2 writes. Read gaps affect `priority`.
- `FastCsvFormatterOptionsArgs` · 8 reads, 8 writes. Read gaps affect `alwaysWriteHeaders`, `delimiter`, `escape`, `includeEndRowDelimiter`, `objectMode`, `quote`, `rowDelimiter`, `writeBOM`.
- `FastCsvParserOptionsArgs` · 16 reads, 16 writes. Read gaps affect `comment`, `delimiter`, `discardUnmappedColumns`, `encoding`, `escape`, `ignoreEmpty`, `ltrim`, `maxRows`, `objectMode`, `quote`, `renameHeaders`, `rtrim`, `skipLines`, `skipRows`, `strictColumnHandling`, `trim`.
- `Fill` · 1 read, 1 write. All passed.
- `FillGradientAngle` · 3 reads, 3 writes. All passed.
- `FillGradientPath` · 2 reads, 2 writes. All passed.
- `FillPattern` · 2 reads, 2 writes. All passed.
- `Font` · 11 reads, 11 writes. Read gaps affect `bold`, `charset`, `family`, `italic`, `name`, `outline`, `scheme`, `size`, `strike`, `underline`, `vertAlign`.
- `GradientStop` · 1 read, 1 write. All passed.
- `HeaderFooter` · 8 reads, 8 writes. Read gaps affect `differentFirst`, `differentOddEven`, `evenFooter`, `evenHeader`, `firstFooter`, `firstHeader`, `oddFooter`, `oddHeader`.
- `IconSetRuleType` · 6 reads, 6 writes. Read gaps affect `iconSet`, `priority`.
- `Image` · 3 reads, 3 writes. All passed.
- `ImageHyperlinkValue` · 2 reads, 2 writes. All passed.
- `JSZipGeneratorOptions` · 1 read, 1 write. All passed.
- `Location` · 4 reads, 4 writes. All passed.
- `Margins` · 6 reads, 6 writes. All passed.
- `Media` · 3 reads, 3 writes. All passed.
- `PageSetup` · 20 reads, 20 writes. Read gaps affect `firstPageNumber`, `printArea`, `printTitlesColumn`, `printTitlesRow`.
- `Protection` · 2 reads, 2 writes. Read gaps affect `hidden`, `locked`.
- `RichText` · 1 read, 1 write. All passed.
- `RowBreak` · 4 reads, 4 writes. All passed.
- `RowModel` · 7 reads, 7 writes. Read gaps affect `height`.
- `Style` · 1 read, 1 write. Read gaps affect `numFmt`.
- `TableColumnProperties` · 5 reads, 5 writes. All passed.
- `TableProperties` · 5 reads, 5 writes. All passed.
- `TableStyleProperties` · 5 reads, 5 writes. Read gaps affect `theme`.
- `TimePeriodRuleType` · 3 reads, 3 writes. Read gaps affect `priority`.
- `Top10RuleType` · 5 reads, 5 writes. Read gaps affect `bottom`, `percent`, `priority`, `rank`.
- `WorkbookModel` · 11 reads, 11 writes. Read gaps affect `category`, `company`, `contentStatus`, `creator`, `description`, `keywords`, `language`, `lastModifiedBy`, `manager`, `subject`, `title`.
- `WorkbookProperties` · 1 read, 1 write. All passed.
- `WorkbookView` · 7 reads, 7 writes. Read gaps affect `activeTab`, `firstSheet`, `height`, `visibility`, `width`, `x`, `y`.
- `WorksheetModel` · 2 reads, 2 writes. All passed.
- `WorksheetProperties` · 6 reads, 6 writes. Read gaps affect `showGridLines`.
- `WorksheetProtection` · 16 reads, 16 writes. All passed.
- `WorksheetView` · 9 reads, 9 writes. Read gaps affect `activeCell`, `rightToLeft`, `showGridLines`, `showRowColHeaders`, `showRuler`, `state`, `zoomScaleNormal`, `zoomScale`.
- `WorksheetViewCommon` · 7 reads, 7 writes. Read gaps affect `activeCell`, `rightToLeft`, `showGridLines`, `showRowColHeaders`, `showRuler`, `zoomScaleNormal`, `zoomScale`.
- `WorksheetViewFrozen` · 5 reads, 5 writes. All passed.
- `WorksheetViewNormal` · 2 reads, 2 writes. Read gaps affect `state`, `style`.
- `WorksheetViewSplit` · 6 reads, 6 writes. All passed.
- `XlsxWriteOptions` · 3 reads, 3 writes. Read gaps affect `filename`, `useSharedStrings`, `useStyles`.
- `stream.xlsx.ArchiverZipOptions` · 4 reads, 4 writes. All passed.
- `stream.xlsx.WorkbookStreamReaderOptions` · 5 reads, 5 writes. All passed.
- `stream.xlsx.WorkbookStreamWriterOptions` · 3 reads, 3 writes. Read gaps affect `filename`, `useSharedStrings`, `useStyles`.
- `stream.xlsx.WorkbookWriterOptions` · 3 reads, 3 writes. Read gaps affect `filename`, `useSharedStrings`, `useStyles`.
- `stream.xlsx.WorksheetReaderOptions` · 1 read, 1 write. All passed.
- `stream.xlsx.ZlibOptions` · 7 reads, 7 writes. All passed.

## Scalar reads after allowing missing values

Compiled all 427 property reads twice more against each library. The first extra assignment allows undefined in addition to the ExcelJS type. The second also allows null. The three counts in each group are mutually exclusive. All original strict assignments remain in the inventory above.

- The 17 runtime owners have 38 reads that pass with undefined, 0 that also need null and 3 that still fail with both.
- The additional records have 126 reads that pass with undefined, 7 that also need null and 10 that still fail with both.

The [runtime comparison](../test/compare-record-reads.mjs) covers the 20 fields that still fail after adding undefined. The other 164 original read differences pass with undefined alone. These checks concern declarations. A missing value in a real workbook still needs a guard or a default.

- `Cell.col` expects `string` in ExcelJS. ExcelTS exposes `number`.
- `Cell.row` expects `string` in ExcelJS. ExcelTS exposes `number`.
- `Row.dimensions` expects `number` in ExcelJS. ExcelTS exposes `{ min: number; max: number; } | null`.
- `DataValidation.type` expects `"list" | "whole" | "decimal" | "date" | "textLength" | "custom"` in ExcelJS. ExcelTS exposes `"list" | "whole" | "decimal" | "date" | "textLength" | "custom" | "time" | "any"`.
- `CellModel.text` expects `undefined | string` in ExcelJS. ExcelTS exposes `Editable<HyperlinkLabel> | undefined`.
- `HeaderFooter.oddHeader` expects `string` in ExcelJS. ExcelTS exposes `string | null | undefined`. Allowing null resolves this assignment.
- `HeaderFooter.oddFooter` expects `string` in ExcelJS. ExcelTS exposes `string | null | undefined`. Allowing null resolves this assignment.
- `HeaderFooter.evenHeader` expects `string` in ExcelJS. ExcelTS exposes `string | null | undefined`. Allowing null resolves this assignment.
- `HeaderFooter.evenFooter` expects `string` in ExcelJS. ExcelTS exposes `string | null | undefined`. Allowing null resolves this assignment.
- `HeaderFooter.firstHeader` expects `string` in ExcelJS. ExcelTS exposes `string | null | undefined`. Allowing null resolves this assignment.
- `HeaderFooter.firstFooter` expects `string` in ExcelJS. ExcelTS exposes `string | null | undefined`. Allowing null resolves this assignment.
- `Cvfo.value` expects `undefined | number` in ExcelJS. ExcelTS exposes `string | number | undefined`.
- `CellIsRuleType.operator` expects `undefined | "between" | "equal" | "greaterThan" | "lessThan"` in ExcelJS. ExcelTS exposes `"between" | "notBetween" | "equal" | "notEqual" | "greaterThan" | "lessThan" | "greaterThanOrEqual" | "lessThanOrEqual" | undefined`.
- `IconSetRuleType.iconSet` expects `undefined | "5Arrows" | "5ArrowsGray" | "5Boxes" | "5Quarters" | "5Rating" | "4Arrows" | "4ArrowsGray" | "4Rating" | "4RedToBlack" | "4TrafficLights" | "NoIcons" | "3Arrows" | "3ArrowsGray" | "3Flags" | "3Signs" | "3Stars" | "3Symbols" | "3Symbols2" | "3TrafficLights1" | "3TrafficLights2" | "3Triangles"` in ExcelJS. ExcelTS exposes `"5Arrows" | "5ArrowsGray" | "5Boxes" | "5Quarters" | "5Rating" | "4Arrows" | "4ArrowsGray" | "4Rating" | "4RedToBlack" | "4TrafficLights" | "NoIcons" | "3Arrows" | "3ArrowsGray" | "3Flags" | "3Signs" | "3Stars" | "3Symbols" | "3Symbols2" | "3TrafficLights1" | "3TrafficLights2" | "3Triangles" | "3TrafficLights" | undefined`.
- `ContainsTextRuleType.operator` expects `undefined | "containsText" | "containsBlanks" | "notContainsBlanks" | "containsErrors" | "notContainsErrors"` in ExcelJS. ExcelTS exposes `"endsWith" | "containsText" | "containsBlanks" | "notContainsBlanks" | "containsErrors" | "notContainsErrors" | "notContainsText" | "beginsWith" | undefined`.
- `ConditionalFormattingRule.type` expects `"containsText" | "expression" | "cellIs" | "top10" | "aboveAverage" | "colorScale" | "iconSet" | "timePeriod" | "dataBar"` in ExcelJS. ExcelTS exposes `"containsText" | "expression" | "cellIs" | "top10" | "aboveAverage" | "colorScale" | "iconSet" | "timePeriod" | "dataBar" | "duplicateValues" | "uniqueValues"`.
- `FastCsvParserOptionsArgs.quote` expects `null | string` in ExcelJS. ExcelTS exposes `string | false | null | undefined`.
- `Address.col` expects `string` in ExcelJS. ExcelTS exposes `string | number`.
- `Address.row` expects `string` in ExcelJS. ExcelTS exposes `string | number`.
- `TableStyleProperties.theme` expects a built-in table theme or undefined in ExcelJS. ExcelTS exposes `TableTheme | null | undefined`. Allowing null resolves this assignment.

## Object property assignments

Across the same 17 runtime owners, 83 declared non-callable properties have at least one object type in the union. These include arrays and Dates. Of 56 incompatible reads, 14 pass when the destination allows undefined. Allowing null as well resolves no further differences. The other 42 need additional changes.

ExcelJS accepts 62 writes and marks 21 properties readonly. ExcelTS rejects 1 of those writes, including 1 to readonly properties. A diagnostic code in the table refers to the strict assignment.

The probes import the original ExcelJS types and use indexed access for the expected read type and the input to each setter. For example, a consumer can pass a value of type `Reference.Worksheet["columns"]` to the replacement worksheet. A failed structural comparison can come from nested model members, recursive workbook references or private class fields. It does not establish that a runtime member is missing. See [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).

| Property                                    | Read      | Write             |
| ------------------------------------------- | --------- | ----------------- |
| `Cell.worksheet`                            | TS2322    | readonly upstream |
| `Cell.workbook`                             | TS2322    | readonly upstream |
| `Cell.master`                               | TS2322    | readonly upstream |
| `Cell.fullAddress`                          | pass      | readonly upstream |
| `Cell.model`                                | TS2322    | pass              |
| `Cell.names`                                | pass      | pass              |
| `Cell.dataValidation`                       | TS2322    | pass              |
| `Cell.value`                                | TS2322    | pass              |
| `Cell.note`                                 | undefined | pass              |
| `Cell.result`                               | TS2322    | readonly upstream |
| `Cell.style`                                | pass      | pass              |
| `Cell.font`                                 | undefined | pass              |
| `Cell.alignment`                            | undefined | pass              |
| `Cell.protection`                           | undefined | pass              |
| `Cell.border`                               | undefined | pass              |
| `Cell.fill`                                 | undefined | pass              |
| `Row.worksheet`                             | TS2322    | readonly upstream |
| `Row.model`                                 | TS2322    | pass              |
| `Row.values`                                | TS2322    | pass              |
| `Row.font`                                  | undefined | pass              |
| `Row.alignment`                             | undefined | pass              |
| `Row.protection`                            | undefined | pass              |
| `Row.border`                                | undefined | pass              |
| `Row.fill`                                  | undefined | pass              |
| `Column.header`                             | pass      | pass              |
| `Column.style`                              | pass      | pass              |
| `Column.values`                             | TS2322    | pass              |
| `Column.worksheet`                          | TS2322    | readonly upstream |
| `Column.headers`                            | TS2322    | readonly upstream |
| `Column.border`                             | pass      | pass              |
| `Column.fill`                               | pass      | pass              |
| `Column.font`                               | pass      | pass              |
| `Column.alignment`                          | pass      | pass              |
| `Column.protection`                         | pass      | pass              |
| `Anchor.worksheet`                          | TS2322    | pass              |
| `Worksheet.workbook`                        | TS2322    | readonly upstream |
| `Worksheet.dimensions`                      | TS2322    | readonly upstream |
| `Worksheet.pageSetup`                       | TS2322    | pass              |
| `Worksheet.headerFooter`                    | TS2322    | pass              |
| `Worksheet.properties`                      | TS2322    | pass              |
| `Worksheet.views`                           | pass      | pass              |
| `Worksheet.autoFilter`                      | pass      | pass              |
| `Worksheet.lastColumn`                      | TS2322    | readonly upstream |
| `Worksheet.columns`                         | TS4104    | pass              |
| `Worksheet.lastRow`                         | TS2322    | readonly upstream |
| `Worksheet.model`                           | TS2322    | pass              |
| `DefinedNames.model`                        | pass      | pass              |
| `Workbook.created`                          | pass      | pass              |
| `Workbook.modified`                         | pass      | pass              |
| `Workbook.lastPrinted`                      | undefined | pass              |
| `Workbook.properties`                       | pass      | pass              |
| `Workbook.calcProperties`                   | pass      | pass              |
| `Workbook.xlsx`                             | TS2322    | readonly upstream |
| `Workbook.csv`                              | TS2322    | readonly upstream |
| `Workbook.definedNames`                     | TS2322    | readonly upstream |
| `Workbook.model`                            | TS2322    | pass              |
| `Workbook.views`                            | TS2322    | pass              |
| `Workbook.worksheets`                       | TS4104    | TS2540            |
| `Table.style`                               | TS2322    | pass              |
| `Table.columns`                             | pass      | pass              |
| `Table.rows`                                | pass      | pass              |
| `stream.xlsx.WorkbookWriter.created`        | pass      | pass              |
| `stream.xlsx.WorkbookWriter.modified`       | pass      | pass              |
| `stream.xlsx.WorkbookWriter.lastPrinted`    | undefined | pass              |
| `stream.xlsx.WorkbookWriter.properties`     | pass      | pass              |
| `stream.xlsx.WorkbookWriter.calcProperties` | pass      | pass              |
| `stream.xlsx.WorkbookWriter.xlsx`           | TS2322    | readonly upstream |
| `stream.xlsx.WorkbookWriter.csv`            | TS2322    | readonly upstream |
| `stream.xlsx.WorkbookWriter.definedNames`   | TS2322    | readonly upstream |
| `stream.xlsx.WorkbookWriter.model`          | TS2322    | pass              |
| `stream.xlsx.WorkbookWriter.views`          | TS2322    | pass              |
| `stream.xlsx.WorkbookWriter.worksheets`     | TS4104    | pass              |
| `stream.xlsx.WorkbookReader.created`        | pass      | pass              |
| `stream.xlsx.WorkbookReader.modified`       | pass      | pass              |
| `stream.xlsx.WorkbookReader.lastPrinted`    | undefined | pass              |
| `stream.xlsx.WorkbookReader.properties`     | pass      | pass              |
| `stream.xlsx.WorkbookReader.calcProperties` | pass      | pass              |
| `stream.xlsx.WorkbookReader.xlsx`           | TS2322    | readonly upstream |
| `stream.xlsx.WorkbookReader.csv`            | TS2322    | readonly upstream |
| `stream.xlsx.WorkbookReader.definedNames`   | TS2322    | readonly upstream |
| `stream.xlsx.WorkbookReader.model`          | TS2322    | pass              |
| `stream.xlsx.WorkbookReader.views`          | TS2322    | pass              |
| `stream.xlsx.WorkbookReader.worksheets`     | TS4104    | pass              |

## Reproduce

Install ExcelJS 4.4.0 and TypeScript 5.9.3 in a separate npm prefix. Build ExcelTS and run `node test/api-inventory.mjs "$prefix"`. Pass a second prefix for TypeScript if the tools are installed separately. TypeScript 5 supplies the compiler API for this isolated check. The project build uses the compiler pinned in package.json.
