import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Notes');
worksheet.getCell('C1').note = {};
worksheet.getCell('D1').note = { editAs: 'oneCells' };
const automatic: Excel.Comment = {
  texts: [{ text: 'Review' }],
  margins: { inset: [0.21, 0.32, 0.43, 0.54] },
};
worksheet.getCell('F1').note = automatic;
worksheet.getCell('G1').note = { texts: [{ text: 'Review' }], protection: { locked: 'False' } };
worksheet.getCell('H1').note = { texts: [{ text: 'Review' }], protection: { lockText: 'False' } };
const reloaded = worksheet.getCell('F1').note;
if (reloaded && typeof reloaded !== 'string') void reloaded.margins?.inset?.[0];
const emptyNote: Excel.Comment = { texts: [] };
worksheet.getCell('E1').note = emptyNote;
emptyNote.texts?.push({ text: 'Added later' });

// Plain text and rich text notes from the Cell Comments example.
worksheet.getCell('A1').note = 'Hello, ExcelJS!';
worksheet.getCell('B1').note = {
  texts: [
    {
      font: { size: 12, color: { theme: 0 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: 'This is ',
    },
    {
      font: { italic: true, size: 12, color: { theme: 0 }, name: 'Calibri', scheme: 'minor' },
      text: 'a',
    },
    {
      font: { size: 12, color: { theme: 1 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: ' ',
    },
    {
      font: { size: 12, color: { argb: 'FFFF6600' }, name: 'Calibri', scheme: 'minor' },
      text: 'colorful',
    },
    {
      font: { size: 12, color: { theme: 1 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: ' text ',
    },
    {
      font: { size: 12, color: { argb: 'FFCCFFCC' }, name: 'Calibri', scheme: 'minor' },
      text: 'with',
    },
    {
      font: { size: 12, color: { theme: 1 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: ' in-cell ',
    },
    {
      font: {
        bold: true,
        size: 12,
        color: { theme: 1 },
        name: 'Calibri',
        family: 2,
        scheme: 'minor',
      },
      text: 'format',
    },
  ],
  margins: { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] },
  protection: { locked: 'True', lockText: 'False' },
  editAs: 'twoCells',
};

const noteCell: Excel.Cell = worksheet.getCell('B1');
const note = noteCell.note;
if (typeof note === 'string' || note === undefined) throw new Error('Expected a rich text note');

// Direct edits from the margins, protection, and EditAs property examples.
note.margins = { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] };
note.protection = { locked: 'False', lockText: 'False' };
note.editAs = 'twoCells';
note.texts = [{ text: 'Updated note text' }];

const noteTexts = note.texts;
const noteMargins = note.margins;
const noteProtection = note.protection;
const noteEditAs = note.editAs;
void [noteTexts, noteMargins, noteProtection, noteEditAs];

note.texts.push({ text: '!', font: { bold: true, color: { argb: 'FF112233' } } });
const run = note.texts[1]!;
run.text = 'Edited';
if (run.font?.color) run.font.color.argb = 'FF118855';
if (note.margins.inset) note.margins.inset[0] = 0.5;
note.protection.locked = 'True';
