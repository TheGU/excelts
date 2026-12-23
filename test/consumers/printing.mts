import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Print Sheet', {
  pageSetup: { paperSize: 9, orientation: 'landscape' },
});
const worksheetWriter = new Excel.stream.xlsx.WorkbookWriter({}).addWorksheet('Print Stream', {
  pageSetup: { fitToPage: true, fitToHeight: 5, fitToWidth: 7 },
  headerFooter: { firstHeader: 'Hello Exceljs', firstFooter: 'Hello World' },
});

// The reference enum omits A3. Exercise that code in the ExcelTS-only consumer.
const paperSizes: Excel.PaperSize[] = [
  Excel.PaperSize.Legal,
  Excel.PaperSize.Executive,
  Excel.PaperSize.A4,
  Excel.PaperSize.A5,
  Excel.PaperSize.B5,
  Excel.PaperSize.Envelope_10,
  Excel.PaperSize.Envelope_DL,
  Excel.PaperSize.Envelope_C5,
  Excel.PaperSize.Envelope_B5,
  Excel.PaperSize.Envelope_Monarch,
  Excel.PaperSize.Double_Japan_Postcard_Rotated,
  Excel.PaperSize.K16_197x273_mm,
];
for (const paperSize of paperSizes) worksheet.pageSetup.paperSize = paperSize;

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
worksheet.pageSetup.printArea = 'C:E';
worksheetWriter.pageSetup.printArea = '1:3';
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
worksheet.headerFooter.evenHeader = '&L&G&C&A&R&P of &N';
worksheet.headerFooter.evenFooter = '&D &T &B &I &U &"Arial" &12 &KCCCCCC';

worksheet.getRow(4).addPageBreak();
worksheet.getRow(6).addPageBreak(2);
worksheet.getRow(8).addPageBreak(2, 9);
const breaks: Excel.RowBreak[] = worksheet.model.rowBreaks;
worksheet.model = { ...worksheet.model, rowBreaks: breaks };

void [worksheetWriter];
