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
