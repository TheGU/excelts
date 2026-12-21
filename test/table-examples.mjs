// ExcelJS 4.4.0 README table examples. The edit blocks need different source dimensions.
export function exampleTable() {
  return {
    name: 'MyTable',
    ref: 'A1',
    headerRow: true,
    totalsRow: true,
    style: { theme: 'TableStyleDark3', showRowStripes: true },
    columns: [
      { name: 'Date', totalsRowLabel: 'Totals:', filterButton: true },
      { name: 'Amount', totalsRowFunction: 'sum', filterButton: false },
    ],
    rows: [
      [new Date('2019-07-20'), 70.1],
      [new Date('2019-07-21'), 70.6],
      [new Date('2019-07-22'), 70.1],
    ],
  };
}

export function changeColumn(table) {
  const column = table.getColumn(1);
  column.name = 'Code';
  column.filterButton = true;
  column.style = { font: { bold: true, name: 'Comic Sans MS' } };
  column.totalsRowLabel = 'Totals';
  column.totalsRowFunction = 'custom';
  column.totalsRowFormula = 'ROW()';
  column.totalsRowResult = 10;
  table.commit();
}
