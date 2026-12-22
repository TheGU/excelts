import * as Excel from 'exceljs';

// ExcelJS declares strings for the coordinates and a number for dimensions.
// Accept either declaration and narrow to the observed values before use.
function coordinate(value: string | number): number {
  return typeof value === 'number' ? value : Number(value);
}
function width(bounds: number | { min: number; max: number } | null): number {
  if (bounds === null) return 0;
  return typeof bounds === 'number' ? bounds : bounds.max - bounds.min + 1;
}

function describe(row: Excel.Row, area: Excel.Range) {
  const cell = row.getCell(2);
  const position: [number, number] = [coordinate(cell.row), coordinate(cell.col)];
  const labels: string[] = [
    cell.hyperlink ?? '',
    cell.name ?? '',
    cell.formula ?? '',
    cell.numFmt ?? '',
    row.numFmt ?? '',
    area.sheetName ?? '',
  ];
  const height: number = row.height ?? 15;
  return { position, labels, height, width: width(row.dimensions) };
}

function metadata(
  book: Excel.Workbook | Excel.stream.xlsx.WorkbookWriter | Excel.stream.xlsx.WorkbookReader,
): string[] {
  return [
    book.category,
    book.company,
    book.creator,
    book.description,
    book.keywords,
    book.lastModifiedBy,
    book.manager,
    book.subject,
    book.title,
  ].map((value) => value ?? '');
}

const workbook = new Excel.Workbook();
const worksheet = workbook.addWorksheet('Scalars');
describe(worksheet.getRow(2), worksheet.dimensions);
metadata(workbook);
metadata(new Excel.stream.xlsx.WorkbookWriter({}));
metadata(new Excel.stream.xlsx.WorkbookReader('scalars.xlsx', {}));

function totals(column: Excel.TableColumn) {
  const visible: boolean = column.filterButton ?? false;
  const label: string = column.totalsRowLabel ?? '';
  const operation: string = column.totalsRowFunction ?? 'none';
  const formula: string = column.totalsRowFormula ?? '';
  return { visible, label, operation, formula };
}
void totals;
