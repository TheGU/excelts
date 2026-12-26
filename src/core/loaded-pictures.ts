import { byteView } from './bytes.js';
import type { WorkbookImage } from './image.js';

export interface PictureBook {
  getImage(id: number): WorkbookImage | undefined;
}
interface PictureRecord {
  readonly imageId: number;
}

// Where the picture of a cell or a header was loaded, and its ID there. A program written for
// ExcelJS copies such records to other workbooks without knowing of the pictures.
const sources = new WeakMap<PictureRecord, { book: PictureBook; imageId: number }>();

export function markLoaded(record: PictureRecord, book: PictureBook): void {
  sources.set(record, { book, imageId: record.imageId });
}

export function copySource<T extends PictureRecord>(from: PictureRecord, to: T): T {
  const source = sources.get(from);
  if (source) sources.set(to, source);
  return to;
}

/** Whether the ID of a loaded picture means another picture, or none, in this workbook. */
export function isForeign(record: PictureRecord, book: PictureBook): boolean {
  const source = sources.get(record);
  // A changed ID is a choice of the program.
  if (!source || source.book === book || source.imageId !== record.imageId) return false;
  return !sameImage(source.book.getImage(source.imageId), book.getImage(record.imageId));
}

function sameImage(a: WorkbookImage | undefined, b: WorkbookImage | undefined): boolean {
  if (!a || !b) return false;
  if (a === b) return true;
  const [bytes, others] = [byteView(a.buffer), byteView(b.buffer)];
  return (
    a.extension === b.extension &&
    bytes !== undefined &&
    bytes.length === others?.length &&
    (a.buffer === b.buffer || bytes.every((byte, i) => byte === others[i]))
  );
}
