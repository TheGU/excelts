import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Print Sheet', {
  pageSetup: { paperSize: 9, orientation: 'landscape' },
});
const worksheetWriter = new Excel.stream.xlsx.WorkbookWriter({}).addWorksheet('Print Stream', {
  pageSetup: { fitToPage: true, fitToHeight: 5, fitToWidth: 7 },
  headerFooter: { firstHeader: 'Hello Exceljs', firstFooter: 'Hello World' },
});

const printSettings: Partial<Excel.PageSetup> = { orientation: 'portrait' };
worksheet.pageSetup = printSettings;
printSettings.orientation = 'landscape';
worksheet.pageSetup.margins = {
  left: 0.7,
  right: 0.7,
  top: 0.75,
  bottom: 0.75,
  header: 0.3,
  footer: 0.3,
};
worksheet.pageSetup.printArea = 'A1:G20';
worksheet.pageSetup.printArea = 'A1:G10&&A11:G20';
worksheet.pageSetup.printTitlesRow = '1:3';
worksheet.pageSetup.printTitlesColumn = 'A:C';
worksheet.pageSetup.horizontalDpi = 300;
worksheet.pageSetup.verticalDpi = 300;
worksheet.pageSetup.fitToPage = true;
worksheet.pageSetup.pageOrder = 'overThenDown';
worksheet.pageSetup.blackAndWhite = true;
worksheet.pageSetup.draft = true;
worksheet.pageSetup.cellComments = 'atEnd';
worksheet.pageSetup.errors = 'blank';
worksheet.pageSetup.scale = 90;
worksheet.pageSetup.fitToWidth = 2;
worksheet.pageSetup.fitToHeight = 3;
worksheet.pageSetup.showRowColHeaders = true;
worksheet.pageSetup.showGridLines = true;
worksheet.pageSetup.firstPageNumber = 2;
worksheet.pageSetup.horizontalCentered = true;
worksheet.pageSetup.verticalCentered = true;

const printHeaders: Partial<Excel.HeaderFooter> = worksheet.headerFooter;
worksheet.headerFooter = printHeaders;
printHeaders.oddFooter = 'Page &P of &N';
worksheet.headerFooter.oddFooter = '&LPage &P of &N';
worksheet.headerFooter.oddHeader = '&C&KCCCCCC&"Aril"52 exceljs';
worksheet.headerFooter.oddFooter = '&Lexceljs&C&F&RPage &P';
worksheet.headerFooter.differentFirst = true;
worksheet.headerFooter.differentOddEven = true;
worksheet.headerFooter.firstHeader = 'Hello Exceljs';
worksheet.headerFooter.firstFooter = 'Hello World';
worksheet.headerFooter.evenHeader = '&C&A';
worksheet.headerFooter.evenFooter = '&D &T &B &I &U &"Arial" &12 &KCCCCCC';

void [worksheetWriter];
