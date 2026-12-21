// Use the ExcelJS declaration's string flags for the README's True and False identifiers.
export function exampleNote() {
  return {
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
}

export function addExampleNotes(sheet) {
  sheet.getCell('A1').note = 'Hello, ExcelJS!';
  const cell = sheet.getCell('B1');
  cell.note = exampleNote();
  cell.note.margins = { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] };
  cell.note.protection = { locked: 'False', lockText: 'False' };
  cell.note.editAs = 'twoCells';
}
