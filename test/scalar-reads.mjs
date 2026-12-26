// Keep the paired runtime probe in step with the strict assignment report.
export const metadata = [
  'category',
  'company',
  'creator',
  'description',
  'keywords',
  'lastModifiedBy',
  'manager',
  'subject',
  'title',
];
export const scalarReads = {
  Cell: ['hyperlink', 'name', 'formula', 'numFmt', 'col', 'row'],
  Row: ['dimensions', 'height', 'numFmt'],
  Range: ['sheetName'],
  TableColumn: ['filterButton', 'totalsRowLabel', 'totalsRowFunction', 'totalsRowFormula'],
  Workbook: metadata,
  'stream.xlsx.WorkbookWriter': metadata,
  'stream.xlsx.WorkbookReader': metadata,
};

// Each remaining read is exercised by compare-record-reads.mjs. If the
// declarations change, review the runtime cases before updating these lists.
export const nullReads = [
  'HeaderFooter.oddHeader',
  'HeaderFooter.oddFooter',
  'HeaderFooter.evenHeader',
  'HeaderFooter.evenFooter',
  'HeaderFooter.firstHeader',
  'HeaderFooter.firstFooter',
  'TableStyleProperties.theme',
];
export const presentReads = [
  'Cell.row',
  'Cell.col',
  'CellModel.text',
  'Row.dimensions',
  'Address.row',
  'Address.col',
  'Cvfo.value',
  'ConditionalFormattingRule.type',
  'ContainsTextRuleType.operator',
  'DataValidation.type',
  'IconSetRuleType.iconSet',
  'CellIsRuleType.operator',
  'FastCsvParserOptionsArgs.quote',
];
