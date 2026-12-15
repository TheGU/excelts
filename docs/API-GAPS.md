# Public declaration gaps

Generated from ExcelJS 4.4.0 and the built ExcelTS declarations. This report compares exported names and public member names, including inherited interface members. Overloads, parameter types, enum values, type aliases, runtime exports and behavior require separate checks. An absent type may have a partial inline equivalent. See [workflow coverage](FEATURES.md).

Of 132 upstream exported names including nested namespaces, 66 are absent by name. Another 7 declarations have missing members.

## Missing exported names

- `AboveAverageRuleType`
- `Anchor`
- `Buffer`
- `CellIsOperators`
- `CellIsRuleType`
- `CellMatrix`
- `CellModel`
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
- `Cvfo`
- `DataBarRuleType`
- `ExpressionRuleType`
- `HeaderArray`
- `HeaderTransformFunction`
- `IAnchor`
- `IconSetRuleType`
- `IconSetTypes`
- `Image`
- `ImageHyperlinkValue`
- `ImagePosition`
- `ImageRange`
- `JSZipGeneratorOptions`
- `Media`
- `QuoteColumnMap`
- `QuoteColumns`
- `RowArray`
- `RowHashArray`
- `RowMap`
- `RowModel`
- `RowTransformCallback`
- `RowTransformFunction`
- `Rows`
- `Table`
- `TableColumn`
- `TableColumnProperties`
- `TableProperties`
- `TableStyleProperties`
- `TimePeriodRuleType`
- `TimePeriodTypes`
- `Top10RuleType`
- `WorkbookModel`
- `WorksheetModel`
- `WorksheetProtection`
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

- **Cell** — `addMergeRef`, `destroy`, `merge`, `model`, `note`, `release`, `releaseMergeRef`, `unmerge`
- **DefinedNames** — `getMatrix`
- **Range** — `decode`, `expand`, `expandRow`, `expandToAddress`, `sheetName`
- **Row** — `commit`, `destroy`, `model`
- **Workbook** — `addImage`, `clearThemes`, `getImage`, `model`
- **Worksheet** — `addBackgroundImage`, `addConditionalFormatting`, `addImage`, `addTable`, `commit`, `getBackgroundImageId`, `getImages`, `getTable`, `getTables`, `model`, `protect`, `removeConditionalFormatting`, `removeTable`, `unprotect`
- **XlsxReadOptions** — `ignoreNodes`

## Reproduce

Install ExcelJS 4.4.0 and TypeScript 5.9.3 in a separate npm prefix. Build ExcelTS and run `node test/api-inventory.mjs "$prefix"`. Pass a second prefix for TypeScript if the tools are installed separately. TypeScript 5 supplies the compiler API for this isolated check. The project build uses the compiler pinned in package.json.
