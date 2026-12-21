// ExcelJS 4.4.0 uses the same eight rich text runs for a note and a cell.
import { exampleNote } from './note-examples.mjs';

export function borders() {
  const frame = (style, argb) =>
    Object.fromEntries(
      ['top', 'left', 'bottom', 'right'].map((side) => [
        side,
        { style, ...(argb && { color: { argb } }) },
      ]),
    );
  return {
    A1: frame('thin'),
    A3: frame('double', 'FF00FF00'),
    A5: { diagonal: { up: true, down: true, style: 'thick', color: { argb: 'FFFF0000' } } },
  };
}
export function fills() {
  return [
    { type: 'pattern', pattern: 'darkVertical', fgColor: { argb: 'FFFF0000' } },
    {
      type: 'pattern',
      pattern: 'darkTrellis',
      fgColor: { argb: 'FFFFFF00' },
      bgColor: { argb: 'FF0000FF' },
    },
    { type: 'pattern', pattern: 'solid', fgColor: { argb: 'F08080' } },
    {
      type: 'gradient',
      gradient: 'angle',
      degree: 0,
      stops: [
        { position: 0, color: { argb: 'FF0000FF' } },
        { position: 0.5, color: { argb: 'FFFFFFFF' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    },
    {
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.5, top: 0.5 },
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF00FF00' } },
      ],
    },
  ];
}
export function richValues() {
  return [
    { richText: exampleNote().texts },
    { richText: [{ text: 'This is ' }, { font: { italic: true }, text: 'italic' }] },
  ];
}
export function addDecorationExamples(book) {
  for (const populated of [false, true]) {
    const sheet = book.addWorksheet(populated ? 'Decorated' : 'Blank styles');
    if (populated) for (let i = 1; i <= 5; i++) sheet.getCell(i, 1).value = i;
    for (const [address, border] of Object.entries(borders()))
      sheet.getCell(address).border = border;
    fills().forEach((fill, i) => {
      sheet.getCell(i + 1, 1).fill = fill;
    });
    sheet.getCell('A1').protection = { locked: false, hidden: true };
  }
  const rich = book.addWorksheet('Rich values');
  richValues().forEach((value, i) => {
    rich.getCell(i + 1, 1).value = value;
  });
}
