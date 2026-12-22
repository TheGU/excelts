import { Workbook, xlsxAdapter, type Xlsx } from './workbook.js';
import type { WorkbookModel } from './workbook-model.js';

/** Node ExcelJS also exposes a plain model holder without a worksheet editing API. */
export class ModelContainer {
  constructor(public model?: WorkbookModel) {}
  #snapshot() {
    if (!this.model) throw new Error('ModelContainer requires a model for export');
    const book = new Workbook();
    book.model = this.model;
    return book;
  }
  #publish(book: Workbook) {
    this.model = book.model;
    return this;
  }
  readonly xlsx: Xlsx<ModelContainer> = xlsxAdapter<ModelContainer>(this, {
    load: async (input, options) => this.#publish(await new Workbook().xlsx.load(input, options)),
    read: async (source, options) => this.#publish(await new Workbook().xlsx.read(source, options)),
    readFile: async (path, options) =>
      this.#publish(await new Workbook().xlsx.readFile(path, options)),
    write: async (stream, options) => this.#snapshot().xlsx.write(stream, options),
    writeFile: async (path, options) => this.#snapshot().xlsx.writeFile(path, options),
    writeBuffer: async (options) => this.#snapshot().xlsx.writeBuffer(options),
  });
}
