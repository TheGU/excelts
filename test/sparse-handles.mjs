// Public find calls can create a handle for a logical position in a merge.
// Inspect storage directly when checking whether a bulk operation stayed sparse.
export function storedRow(sheet, number) {
  return sheet.allocatedRows().find((row) => row.number === number);
}

export function storedCell(sheet, address) {
  for (const row of sheet.allocatedRows()) {
    const match = row.allocatedCells().find((cell) => cell.address === address);
    if (match) return match;
  }
}
