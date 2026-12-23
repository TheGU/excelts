import * as Excel from 'exceljs';

// The upstream declaration requires Anchor instances for two-cell bounds.
// The runtime comparison also exercises the plain points from the README.
declare const fs: { readFileSync(path: string): Excel.Buffer };
declare function makeAnchor(position: { col: number; row: number }): Excel.Anchor;

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Images');

// Add images by filename, buffer, and data URI.
const imageId1: number = workbook.addImage({ filename: 'path/to/image.jpg', extension: 'jpeg' });
const imageId2: number = workbook.addImage({
  buffer: fs.readFileSync('path/to/image.png'),
  extension: 'png',
});
const myBase64Image = 'data:image/png;base64,iVBORw0KG...';
const imageId3: number = workbook.addImage({ base64: myBase64Image, extension: 'png' });

// Set an image as the worksheet background.
worksheet.addBackgroundImage(imageId1);

// Cover a cell range.
worksheet.addImage(imageId2, 'B2:D6');

// Cover part of a range using fractional, zero-based cell positions.
worksheet.addImage(imageId2, {
  tl: makeAnchor({ col: 1.5, row: 1.5 }),
  br: makeAnchor({ col: 3.5, row: 5.5 }),
});

// Set how the image is anchored to the cells.
worksheet.addImage(imageId2, {
  tl: makeAnchor({ col: 0.1125, row: 0.4 }),
  br: makeAnchor({ col: 2.101046875, row: 3.4 }),
  editAs: 'oneCell',
});

// Set a fixed image extent in pixels.
worksheet.addImage(imageId2, {
  tl: { col: 0, row: 0 },
  ext: { width: 500, height: 200 },
});

// Attach a hyperlink and tooltip to the image.
worksheet.addImage(imageId3, {
  tl: { col: 0, row: 0 },
  ext: { width: 500, height: 200 },
  hyperlinks: {
    hyperlink: 'http://www.somewhere.com',
    tooltip: 'http://www.somewhere.com',
  },
});

void [imageId1, imageId2, imageId3];

const placed = worksheet.getImages()[0]!.range.tl;
const scale = workbook.addWorksheet('Scale');
placed.worksheet = scale;
placed.worksheet = worksheet;
placed.col = 1.5;
placed.row = 2.25;
placed.nativeCol = 1;
placed.nativeRow = 2;
placed.nativeColOff = 75000;
placed.nativeRowOff = 80000;

const editableLink: Excel.ImageHyperlinkValue = {
  hyperlink: 'https://example.org/overview',
};
const dimensions: Excel.ImagePosition = {
  tl: { col: 1, row: 1 },
  ext: { width: 80, height: 40 },
};
worksheet.addImage(imageId2, { ...dimensions, hyperlinks: editableLink });
editableLink.hyperlink = 'https://example.org/details';
editableLink.tooltip = 'Details';
dimensions.ext.width = 120;
dimensions.ext.height = 60;

const pictureBook = new Excel.Workbook();
const sharedBytes: Excel.Buffer = fs.readFileSync('path/to/image.png');
for (const name of ['One', 'Two']) {
  const sharedImage = pictureBook.addImage({ extension: 'png', buffer: sharedBytes });
  pictureBook.addWorksheet(name).addImage(sharedImage, { ...dimensions, hyperlinks: editableLink });
}
const pictureCopy = new Excel.Workbook();
pictureCopy.model = structuredClone(pictureBook.model);
const copiedBytes = pictureCopy.getImage(0)?.buffer;
if (copiedBytes) {
  const data = copiedBytes instanceof ArrayBuffer ? new Uint8Array(copiedBytes) : copiedBytes;
  const firstByte: number | undefined = data[0];
  void firstByte;
}
const copiedRange = pictureCopy.getWorksheet('One')?.getImages()[0]?.range;
if (copiedRange && 'ext' in copiedRange) {
  const extent = copiedRange.ext;
  if (extent && typeof extent === 'object' && 'width' in extent) extent.width = 77;
}

const editableImage: Excel.Image = { extension: 'png', base64: myBase64Image };
editableImage.base64 = 'aW1hZ2U=';
editableImage.extension = 'gif';
delete editableImage.base64;
editableImage.filename = 'path/to/updated.gif';
const registeredImage = workbook.getImage(imageId3);
if (registeredImage) registeredImage.base64 = myBase64Image;
const imageRecord: Excel.Media = {
  type: 'image',
  name: 'before',
  extension: 'png',
  buffer: fs.readFileSync('path/to/image.png'),
};
declare const mediaType: string, mediaExtension: string;
imageRecord.type = mediaType;
imageRecord.name = 'after';
imageRecord.extension = mediaExtension;

for (const placement of worksheet.getImages()) {
  const id = Number(placement.imageId);
  const media = workbook.getImage(id);
  if (media) void media.extension;
}
