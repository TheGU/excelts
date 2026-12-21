// The README lists the selection and editing flags. The declarations also
// include object and scenario permissions. A short spin count is for tests only.
export const defaults = {
  objects: true,
  scenarios: true,
  selectLockedCells: true,
  selectUnlockedCells: true,
  formatCells: false,
  formatColumns: false,
  formatRows: false,
  insertRows: false,
  insertColumns: false,
  insertHyperlinks: false,
  deleteRows: false,
  deleteColumns: false,
  sort: false,
  autoFilter: false,
  pivotTables: false,
};
export const changed = Object.fromEntries(
  Object.entries(defaults).map(([key, value]) => [key, !value]),
);
export async function addProtectionExamples(book) {
  for (const [name, settings] of [
    ['Permissions', changed],
    ['Permission defaults', defaults],
    ['Removed', {}],
    ['No password', {}],
  ]) {
    const sheet = book.addWorksheet(name);
    sheet.getCell('A1').value = name;
    await sheet.protect(name === 'No password' ? '' : 'the-password', {
      ...settings,
      spinCount: 5,
    });
    if (name === 'Removed') sheet.unprotect();
  }
}
