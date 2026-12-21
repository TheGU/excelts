// One-pixel fixtures for the seven image blocks in the ExcelJS 4.4.0 README.
export const jpeg = Buffer.from(
  '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAYEBQYFBAYGBQYHBwYIChAKCgkJChQODwwQFxQYGBcUFhYaHSUfGhsjHBYWICwgIyYnKSopGR8tMC0oMCUoKSj/wAALCAABAAEBAREA/8QAFAABAAAAAAAAAAAAAAAAAAAACP/EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAD8AVL//2Q==',
  'base64',
);
export const png = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64',
);
export const url = 'http://www.somewhere.com';
export function addImageExamples(book, filename) {
  const sheet = book.addWorksheet('Pictures');
  const background = book.addImage({ filename, extension: 'jpeg' });
  const bytes = book.addImage({ buffer: png, extension: 'png' });
  const data = book.addImage({
    base64: 'data:image/png;base64,' + png.toString('base64'),
    extension: 'png',
  });
  sheet.addBackgroundImage(background);
  sheet.addImage(bytes, 'B2:D6');
  sheet.addImage(bytes, { tl: { col: 1.5, row: 1.5 }, br: { col: 3.5, row: 5.5 } });
  sheet.addImage(data, {
    tl: { col: 0.1125, row: 0.4 },
    br: { col: 2.101046875, row: 3.4 },
    editAs: 'oneCell',
  });
  const fixed = { tl: { col: 0, row: 0 }, ext: { width: 500, height: 200 } };
  sheet.addImage(data, fixed);
  sheet.addImage(data, { ...fixed, hyperlinks: { hyperlink: url, tooltip: url } });
  return sheet;
}
