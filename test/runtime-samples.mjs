// Representative handles for both the Node inventory and declaration cross-check.
import { Readable } from 'node:stream';
import assert from 'node:assert/strict';
import { png } from './image-examples.mjs';
import { metadataFirst } from './reader-fixture.mjs';

export async function samples(lib) {
  const Workbook = new lib.Workbook();
  const Worksheet = Workbook.addWorksheet('Sample');
  const Row = Worksheet.addRow([1]);
  const Column = Worksheet.getColumn(1);
  const Cell = Row.getCell(1);
  const Table = Worksheet.addTable({
    name: 'Items',
    ref: 'B3',
    columns: [{ name: 'Number' }],
    rows: [[1]],
  });
  const { xlsx: Xlsx, csv: Csv, definedNames: DefinedNames } = Workbook;
  const WorkbookWriter = new lib.stream.xlsx.WorkbookWriter({});
  const WorksheetWriter = WorkbookWriter.addWorksheet('Writer');
  WorksheetWriter.addRow([1]).commit();
  await WorkbookWriter.commit();
  Worksheet.getCell('D1').value = { text: 'Visit', hyperlink: 'https://example.org/' };
  const WorkbookReader = new lib.stream.xlsx.WorkbookReader(
    Readable.from([metadataFirst(await Xlsx.writeBuffer())]),
    { hyperlinks: 'emit', styles: 'cache' },
  );
  let WorksheetReader, HyperlinkReader;
  for await (const { eventType, value } of WorkbookReader.parse()) {
    if (eventType === 'worksheet') {
      WorksheetReader = value;
      for await (const row of value) assert.ok(row.number > 0);
    } else if (eventType === 'hyperlinks') {
      HyperlinkReader = value;
      await value.read();
    }
  }
  assert.ok(HyperlinkReader);
  assert.equal(WorksheetReader?.name, 'Sample');
  const pictureId = Workbook.addImage({ extension: 'png', buffer: png });
  Worksheet.addImage(pictureId, 'B2:D4');
  const [ImagePlacement] = Worksheet.getImages();
  return {
    ModelContainer: new lib.ModelContainer(),
    Image: Workbook.getImage(pictureId),
    ImagePlacement,
    Anchor: ImagePlacement.range.tl,
    Workbook,
    Worksheet,
    Row,
    Cell,
    Column,
    Table,
    TableColumn: Table.getColumn(0),
    Xlsx,
    Csv,
    DefinedNames,
    CellMatrix: DefinedNames.getMatrix('Probe'),
    Range: Worksheet.dimensions,
    DataValidations: Worksheet.dataValidations,
    WorkbookWriter,
    WorksheetWriter,
    WorkbookReader,
    WorksheetReader,
    HyperlinkReader,
  };
}
