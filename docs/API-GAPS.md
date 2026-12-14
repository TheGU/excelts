# Public declaration gaps

Generated from ExcelJS 4.4.0 and the built ExcelTS declarations. This report compares exported names and public member names, including inherited interface members. Overloads, parameter types, enum values, type aliases, runtime exports and behavior require separate checks. An absent type may have a partial inline equivalent. See [workflow coverage](FEATURES.md).

Of 132 upstream exported names including nested namespaces, 114 are absent by name. Another 12 declarations have missing members.

## Missing exported names

- `AboveAverageRuleType`
- `Address`
- `Anchor`
- `AutoFilter`
- `Border`
- `BorderDiagonal`
- `BorderStyle`
- `Borders`
- `Buffer`
- `CalculationProperties`
- `CellErrorValue`
- `CellIsOperators`
- `CellIsRuleType`
- `CellMatrix`
- `CellModel`
- `CellRichTextValue`
- `CellSharedFormulaValue`
- `CfvoTypes`
- `ColorScaleRuleType`
- `Comment`
- `CommentEditAs`
- `CommentMargins`
- `CommentProtection`
- `ConditionalFormattingBaseRule`
- `ConditionalFormattingOptions`
- `ConditionalFormattingRule`
- `ContainsTextOperators`
- `ContainsTextRuleType`
- `Csv`
- `CsvReadOptions`
- `CsvWriteOptions`
- `Cvfo`
- `DataBarRuleType`
- `DataValidation`
- `DataValidationOperator`
- `DefinedNames`
- `DefinedNamesModel`
- `DefinedNamesRanges`
- `DocumentType`
- `ErrorValue`
- `ExpressionRuleType`
- `FastCsvFormatterOptionsArgs`
- `FastCsvParserOptionsArgs`
- `FillGradientAngle`
- `FillGradientPath`
- `FillPattern`
- `FillPatterns`
- `FormulaType`
- `GradientStop`
- `HeaderArray`
- `HeaderFooter`
- `HeaderTransformFunction`
- `IAnchor`
- `IconSetRuleType`
- `IconSetTypes`
- `Image`
- `ImageHyperlinkValue`
- `ImagePosition`
- `ImageRange`
- `JSZipGeneratorOptions`
- `Location`
- `Margins`
- `Media`
- `PageSetup`
- `PaperSize`
- `Protection`
- `QuoteColumnMap`
- `QuoteColumns`
- `ReadingOrder`
- `RelationshipType`
- `RichText`
- `RowArray`
- `RowBreak`
- `RowHashArray`
- `RowMap`
- `RowModel`
- `RowTransformCallback`
- `RowTransformFunction`
- `Rows`
- `Style`
- `Table`
- `TableColumn`
- `TableColumnProperties`
- `TableProperties`
- `TableStyleProperties`
- `TimePeriodRuleType`
- `TimePeriodTypes`
- `Top10RuleType`
- `ValueType`
- `WorkbookModel`
- `WorkbookView`
- `WorksheetModel`
- `WorksheetProperties`
- `WorksheetProtection`
- `WorksheetState`
- `WorksheetView`
- `WorksheetViewCommon`
- `WorksheetViewFrozen`
- `WorksheetViewNormal`
- `WorksheetViewSplit`
- `XlsxWriteOptions`
- `config`
- `config.setValue`
- `stream`
- `stream.xlsx`
- `stream.xlsx.ArchiverZipOptions`
- `stream.xlsx.WorkbookReader`
- `stream.xlsx.WorkbookStreamReaderOptions`
- `stream.xlsx.WorkbookStreamWriterOptions`
- `stream.xlsx.WorkbookWriter`
- `stream.xlsx.WorkbookWriterOptions`
- `stream.xlsx.WorksheetReader`
- `stream.xlsx.WorksheetReaderOptions`
- `stream.xlsx.ZlibOptions`

## Missing members of matching declarations

- **AddWorksheetOptions** — `headerFooter`, `pageSetup`, `properties`, `state`
- **Alignment** — `indent`, `readingOrder`, `shrinkToFit`, `textRotation`
- **Cell** — `$col$row`, `addMergeRef`, `addName`, `border`, `dataValidation`, `destroy`, `effectiveType`, `formulaType`, `fullAddress`, `isHyperlink`, `isMergedTo`, `merge`, `model`, `name`, `names`, `note`, `protection`, `release`, `releaseMergeRef`, `removeAllNames`, `removeName`, `sheetName`, `text`, `toCsvString`, `toString`, `type`, `unmerge`, `workbook`, `worksheet`
- **CellFormulaValue** — `date1904`
- **Color** — `theme`
- **Column** — `alignment`, `border`, `collapsed`, `defn`, `eachCell`, `equivalentTo`, `fill`, `font`, `headerCount`, `headers`, `hidden`, `isCustomWidth`, `isDefault`, `numFmt`, `outlineLevel`, `protection`, `style`, `toString`, `values`, `worksheet`
- **Font** — `charset`, `family`, `outline`, `scheme`, `strike`, `vertAlign`
- **Range** — `$b$r`, `$range`, `$shortRange`, `$t$l`, `br`, `containsEx`, `count`, `decode`, `expand`, `expandRow`, `expandToAddress`, `sheetName`, `shortRange`, `tl`, `toString`
- **Row** — `addPageBreak`, `alignment`, `border`, `collapsed`, `commit`, `destroy`, `dimensions`, `fill`, `font`, `getCellEx`, `hidden`, `model`, `numFmt`, `outlineLevel`, `protection`, `splice`, `worksheet`
- **Workbook** — `addImage`, `calcProperties`, `category`, `clearThemes`, `company`, `created`, `creator`, `csv`, `definedNames`, `description`, `getImage`, `keywords`, `lastModifiedBy`, `lastPrinted`, `manager`, `model`, `modified`, `nextId`, `removeWorksheetEx`, `subject`, `title`, `views`
- **Worksheet** — `actualColumnCount`, `addBackgroundImage`, `addConditionalFormatting`, `addImage`, `addRows`, `addTable`, `autoFilter`, `columnCount`, `commit`, `deleteColumnKey`, `destroy`, `duplicateRow`, `eachColumnKey`, `fillFormula`, `findCell`, `findRows`, `getBackgroundImageId`, `getColumnKey`, `getImages`, `getSheetValues`, `getTable`, `getTables`, `hasMerges`, `headerFooter`, `insertRow`, `insertRows`, `lastColumn`, `lastRow`, `mergeCellsWithoutStyle`, `model`, `pageSetup`, `properties`, `protect`, `removeConditionalFormatting`, `removeTable`, `setColumnKey`, `spliceColumns`, `spliceRows`, `state`, `unprotect`, `workbook`
- **XlsxReadOptions** — `ignoreNodes`

## Reproduce

Install ExcelJS 4.4.0 and TypeScript 5.9.3 in a separate npm prefix. Build ExcelTS and run `node test/api-inventory.mjs "$prefix"`. Pass a second prefix for TypeScript if the tools are installed separately. TypeScript 5 supplies the compiler API for this isolated check. The project build uses the compiler pinned in package.json.
