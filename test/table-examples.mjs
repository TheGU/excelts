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

// Use a second "none" to distinguish the first column's label from a blank.
export function totalsTable() {
  return {
    name: 'Stats',
    ref: 'A1',
    totalsRow: true,
    columns: [
      { name: 'Item', totalsRowFunction: 'none' },
      { name: 'Blank', totalsRowFunction: 'none' },
      { name: 'Mean', totalsRowFunction: 'average', totalsRowResult: 0 },
      { name: 'Numbers', totalsRowFunction: 'countNums', totalsRowResult: 3 },
      { name: 'Count', totalsRowFunction: 'count', totalsRowResult: 3 },
      { name: 'High', totalsRowFunction: 'max', totalsRowResult: 2 },
      { name: 'Low', totalsRowFunction: 'min', totalsRowResult: -2 },
      { name: 'Deviation', totalsRowFunction: 'stdDev', totalsRowResult: 2 },
      { name: 'Variance', totalsRowFunction: 'var', totalsRowResult: 4 },
      { name: 'Net', totalsRowFunction: 'sum', totalsRowResult: 0 },
      {
        name: 'Positive',
        totalsRowFunction: 'custom',
        totalsRowFormula: 'SUM(J2:J4)>0',
        totalsRowResult: false,
      },
    ],
    rows: [-2, 0, 2].map((n) => [String(n), null, ...Array(9).fill(n)]),
  };
}
