import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Protection');

// Every sheet permission and the README's spinCount option are typed.
const completePermissions: Excel.WorksheetProtection = {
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
  objects: false,
  scenarios: false,
  spinCount: 100_000,
};
const options: Partial<Excel.WorksheetProtection> = {
  selectLockedCells: false,
  sort: true,
  autoFilter: true,
};
const protectedSheet: Promise<void> = worksheet.protect('the-password', options);
await protectedSheet;
const removed: void = worksheet.unprotect();
await worksheet.protect('the-password', completePermissions);
void removed;
