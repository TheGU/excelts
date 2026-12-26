import { relationshipTypes } from './xlsx/xml.js';
import { isCompound } from './xlsx/crypto/signature.js';
import { WorkbookInput } from './xlsx/reader/input.js';
import {
  workbookModel,
  restoreWorkbook,
  type WorkbookModel,
  type WorkbookModelInput,
  type LiveWorksheet,
  type ModelDetails,
} from './workbook-model.js';
import {
  imageCapture,
  imageSource,
  imageMedia,
  imageStem,
  type Image,
  type WorkbookImage,
  type ImagePart,
} from './core/image.js';
import { csvAdapter } from './csv/index.js';
import type { Csv } from './csv/types.js';
import { DefinedNames } from './core/defined-names.js';
import { initialPageSetup, type PageSetup } from './core/page-setup.js';
import type { HeaderFooter } from './core/header-footer.js';
import type { AutoFilter } from './core/filter.js';
import { checkedDefaultFont, newWorkbookFont, type Color, type Font } from './core/style.js';
import type { WorksheetProperties } from './core/properties.js';
import type { WorkbookView, CalculationProperties } from './xlsx/workbook-views.js';
import type { WorksheetView } from './core/views.js';
import {
  ProtectionState,
  protectBook,
  workbookSettings,
  checkedWorkbookProtection,
  type WorkbookProtection,
  type WorkbookProtectionOptions,
} from './core/protection.js';
import { adapt, promised } from './promise.js';
import { Budget, type XlsxReadOptions } from './xlsx/reader/budget.js';
import {
  collectBytes,
  readableInput,
  writeBytes,
  type DocumentInput,
  type DocumentOutput,
} from './platform/streams.js';
import { createPartWriters, type PartWriters } from './xlsx/part-writers.js';
import { partReaders, type PartReaders, type WorkbookPart } from './xlsx/reader/parts.js';
import { documentSource, fileSource, outputBytes, saveFile } from '#file';
import { Worksheet, type WorksheetState } from './core/worksheet.js';
import { assignedSheetName, sheetNameOrDefault } from './core/sheet-name.js';
import { writeSettings, type XlsxWriteOptions } from './xlsx/write-options.js';
import { writeXlsx } from './xlsx/write.js';

export interface AddWorksheetOptions {
  autoFilter?: AutoFilter;
  state?: WorksheetState;
  properties?: Partial<WorksheetProperties>;
  headerFooter?: HeaderFooter;
  pageSetup?: Partial<PageSetup>;
  views?: readonly WorksheetView[];
}
// Older document callers passed the color itself as the second argument.
function isTabColor(input: AddWorksheetOptions | Color): input is Color {
  return (
    'argb' in input || 'theme' in input || 'indexed' in input || 'auto' in input || 'tint' in input
  );
}

export interface WorkbookProperties {
  date1904: boolean;
}
// Written bytes always have their own ArrayBuffer, which DOM types such as
// BlobPart require. An intersection also compiles before Uint8Array was generic.
export type WrittenBytes = Uint8Array & { readonly buffer: ArrayBuffer };

export interface Xlsx<Owner = Workbook> extends PartReaders, PartWriters {
  // Optional, so that an object literal still fits Partial<Xlsx>.
  readonly constructor: Function & { readonly RelType?: typeof relationshipTypes };
  readonly workbook: Owner;
  /** @deprecated Use read instead. */
  createInputStream(options?: XlsxReadOptions): never;
  /** Load a document from its bytes. As in ExcelJS, a call without type checks may
   * also pass a Blob, a File, a binary string, an array of byte values or a promise. */
  load(
    ...args:
      | [input: Uint8Array | ArrayBuffer, options?: XlsxReadOptions]
      | [input: string, options: XlsxReadOptions & { base64: true }]
  ): Promise<Owner>;
  read(source: DocumentInput<Uint8Array>, options?: XlsxReadOptions): Promise<Owner>;
  readFile(path: string, options?: XlsxReadOptions): Promise<Owner>;
  write(stream: DocumentOutput, options?: XlsxWriteOptions): Promise<void>;
  writeBuffer(options?: XlsxWriteOptions): Promise<WrittenBytes>;
  writeFile(path: string, options?: XlsxWriteOptions): Promise<void>;
}

class XlsxAdapter<Owner> {
  static readonly RelType = relationshipTypes;
  declare readonly ['constructor']: Function & Partial<Pick<typeof XlsxAdapter, 'RelType'>>;

  constructor(readonly workbook: Owner) {
    // Keep the owner link out of JSON serialization and prevent rebinding.
    Object.defineProperty(this, 'workbook', {
      enumerable: false,
      writable: false,
      configurable: false,
    });
  }
}

/** @internal */
export function xlsxAdapter<T>(
  owner: T,
  methods: Omit<
    Xlsx<T>,
    'constructor' | 'workbook' | 'createInputStream' | keyof PartReaders | keyof PartWriters
  >,
): Xlsx<T> {
  return Object.assign(new XlsxAdapter(owner), {
    ...partReaders,
    ...createPartWriters(() => new Workbook()),
    createInputStream() {
      throw new Error('XLSX#createInputStream is deprecated. Use xlsx.read instead.');
    },
    load: promised(methods.load),
    read: promised(methods.read),
    readFile: promised(methods.readFile),
    write: promised(methods.write),
    writeFile: promised(methods.writeFile),
    writeBuffer: promised(methods.writeBuffer),
  });
}

// A streaming compatibility list can hold worksheet handles from another library.
type ListedCell = { readonly value: unknown };
type ListedWorksheet = Omit<LiveWorksheet, 'getRow'> & {
  getCell(address: string): ListedCell;
  getRow(index: number): { getCell(index: number | string): ListedCell };
};

// Records that addImage registered with a path. Only they may name a file to read.
const fileImages = new WeakSet<WorkbookImage>();

export abstract class WorkbookBase {
  abstract get model(): WorkbookModel | WorkbookPart | undefined;
  creator: string | undefined;
  lastModifiedBy: string | undefined;
  title: string | undefined = '';
  subject: string | undefined = '';
  description: string | undefined = '';
  keywords: string | undefined = '';
  category: string | undefined = '';
  language: string | undefined;
  revision: string | number | Date | undefined;
  contentStatus: string | undefined;
  company: string | undefined = '';
  manager: string | undefined = '';
  created = new Date();
  modified = new Date(this.created);
  lastPrinted: Date | undefined;
  views: WorkbookView[] = [];
  calcProperties: CalculationProperties = { fullCalcOnLoad: true };
  properties: WorkbookProperties = { date1904: false };
  #images: WorkbookImage[] = [];
  /** @internal A streaming writer cannot change the sheets that it has written. */
  get movesReferences(): boolean {
    return false;
  }
  /** @internal */
  protected get streamingImages(): boolean {
    return false;
  }
  addImage(image: Image): number {
    const entry: WorkbookImage = { ...imageSource(image, 'register'), type: 'image' };
    if (entry.filename !== undefined) fileImages.add(entry);
    const id = this.#images.length;
    if (this.streamingImages) entry.name = imageStem(id, true) + '.' + entry.extension;
    this.#images.push(entry);
    return id;
  }
  get media(): WorkbookImage[] {
    return this.#images;
  }
  /** The images of another workbook. The list is copied and the records are shared. */
  set media(value: WorkbookImage[]) {
    if (value === this.#images) return;
    if (this.streamingImages) throw new TypeError('Add streaming images with addImage');
    const images = Array.from(value ?? []);
    const check = imageCapture('export', fileImages);
    images.forEach(check);
    this.#images = images;
  }
  getImage(id: number): WorkbookImage | undefined {
    // ExcelJS indexes an array, so the text of an ID finds its image too.
    return String(Number(id)) === String(id) && Object.hasOwn(this.#images, id)
      ? this.#images[id]
      : undefined;
  }
  /** @internal Returns the ID as a number. */
  checkImage(id: number): number {
    if (!this.getImage(id)) throw new RangeError('Unknown workbook image');
    return Number(id);
  }
  // Capture all selected sources before asynchronous file reads begin.
  #captureImages(mode: 'model' | 'export', start = 0): WorkbookImage[] {
    const images: WorkbookImage[] = [];
    const capture = imageCapture(mode, fileImages);
    const count = this.#images.length;
    for (let id = start; id < count; id++) {
      const entry = this.getImage(id);
      if (!entry) throw new RangeError('Missing workbook image');
      images.push(capture(entry, id));
    }
    return images;
  }
  /** @internal */
  get stylesForExport(): Pick<ModelDetails, 'cellStyles' | 'indexedColors'> {
    return this.#details;
  }
  /** @internal */
  get themeForExport(): string | undefined {
    return this.#details.themes?.theme1;
  }
  /** @internal */
  async mediaForExport(start = 0, signal?: AbortSignal): Promise<ImagePart[]> {
    const result: ImagePart[] = [];
    signal?.throwIfAborted();
    const images = this.#captureImages('export', start);
    for (const [offset, image] of images.entries()) {
      signal?.throwIfAborted();
      const bytes =
        image.filename === undefined
          ? undefined
          : await collectBytes(fileSource(image.filename), new Budget(signal ? { signal } : {}));
      result.push(imageMedia(image, start + offset, bytes, this.streamingImages));
    }
    return result;
  }
  // Identity and tab order are independent. A removed numeric ID may be reused.
  #sheets = new Map<number, Worksheet<this>>();
  #names = new DefinedNames(this.#sheets);
  get definedNames(): DefinedNames {
    return this.#names;
  }

  abstract get worksheets(): readonly ListedWorksheet[];

  readonly #protection = new ProtectionState<WorkbookProtection>();
  get workbookProtection(): WorkbookProtection | undefined {
    return this.#protection.value ?? undefined;
  }
  /** Copy a protection record, such as another workbook's. null or undefined removes it. */
  set workbookProtection(value: WorkbookProtection | null | undefined) {
    this.#protection.value = value == null ? null : checkedWorkbookProtection(value);
  }
  /** Restrict changes to the sheets. It does not encrypt the file. */
  protect(password?: string, options: WorkbookProtectionOptions = {}): Promise<void> {
    return adapt(this.#protect(password, options));
  }
  async #protect(input: unknown, options: WorkbookProtectionOptions): Promise<void> {
    const password = input ?? '';
    if (typeof password !== 'string') throw new TypeError('Expected a workbook password');
    const settings = workbookSettings(options);
    await this.#protection.request((current) => protectBook(password, settings, current));
  }
  unprotect(): void {
    this.#protection.value = null;
  }
  /** @internal Writers wait for a password that is still hashing. */
  holdWorkbookProtection(): Promise<WorkbookProtection | null> | undefined {
    return this.#protection.hold();
  }

  /** @internal Only these registered tabs participate in workbook operations. */
  get registeredWorksheets(): readonly Worksheet<this>[] {
    return [...this.#sheets.values()].sort((a, b) => a.orderNo - b.orderNo || a.id - b.id);
  }

  get nextId(): number {
    let id = 1;
    while (this.#sheets.has(id)) id++;
    return id;
  }

  addWorksheet(name?: string, options: AddWorksheetOptions | string | Color = {}): Worksheet<this> {
    return this.addSheet(Worksheet<this>, name, options);
  }

  /** @internal A streaming writer has no sheets that an import could fill. */
  protected addImportedSheet(name?: string): Worksheet<this> {
    return this.addSheet(Worksheet<this>, name);
  }

  /** @internal Document and streaming sheets share registration and option handling. */
  protected addSheet<T extends Worksheet<this>>(
    Sheet: new (
      owner: this,
      id: number,
      name: string,
      properties?: Partial<WorksheetProperties>,
    ) => T,
    name?: string,
    input: AddWorksheetOptions | string | Color = {},
  ): T {
    const options: AddWorksheetOptions =
      typeof input === 'string'
        ? { properties: { tabColor: { argb: input } } }
        : // As in ExcelJS, anything else, such as a callback index, sets no option.
          typeof input !== 'object' || input === null
          ? {}
          : isTabColor(input)
            ? { properties: { tabColor: input } }
            : input;
    const id = this.nextId;
    const checked = assignedSheetName(sheetNameOrDefault(name, id));
    const sheet = new Sheet(this, id, checked, options.properties);
    // As in ExcelJS, an empty state leaves the sheet visible.
    if (options.state) sheet.state = options.state;
    const { pageSetup } = options;
    if (pageSetup) sheet.pageSetup = initialPageSetup(pageSetup);
    if (options.headerFooter)
      sheet.headerFooter = { ...sheet.headerFooter, ...options.headerFooter };
    const views = options.views ?? undefined;
    if (views !== undefined) sheet.replaceViews(views);
    if (options.autoFilter !== undefined) sheet.autoFilter = options.autoFilter;
    this.#attach(sheet);
    return sheet;
  }

  /** @internal The sheets are keyed by ID. */
  renumberWorksheet(sheet: Worksheet, id: number): void {
    // A removed sheet has no key to move.
    if (this.#sheets.get(sheet.id) !== sheet) return;
    if (this.#sheets.has(id)) throw new RangeError(`Worksheet ID already in use: ${id}`);
    this.#sheets.delete(sheet.id);
    this.#sheets.set(id, sheet as Worksheet<this>);
  }

  #attach(sheet: Worksheet<this>): void {
    const normalized = sheet.name.toLowerCase();
    let last = 0;
    for (const existing of this.#sheets.values()) {
      last = Math.max(last, existing.orderNo);
      if (existing.name.toLowerCase() === normalized)
        throw new Error(`Worksheet name already exists: ${sheet.name}`);
    }
    sheet.orderNo = last + 1;
    this.#sheets.set(sheet.id, sheet);
    this.#names.bind();
  }

  removeWorksheet(idOrName: number | string): void {
    const sheet = this.getWorksheet(idOrName);
    if (sheet) this.removeWorksheetEx(sheet);
  }

  removeWorksheetEx(sheet: Worksheet): void {
    if (this.#sheets.get(sheet.id) === sheet) {
      this.#names.removeSheet(sheet);
      this.#sheets.delete(sheet.id);
    }
  }

  eachSheet(visit: (sheet: Worksheet<this>, id: number) => void): void {
    for (const sheet of this.registeredWorksheets) visit(sheet, sheet.id);
  }

  getWorksheet(idOrName?: number | string): Worksheet<this> | undefined {
    if (typeof idOrName === 'number') return this.#sheets.get(idOrName);
    if (typeof idOrName === 'string') {
      for (const sheet of this.#sheets.values()) if (sheet.name === idOrName) return sheet;
      return undefined;
    }
    // Only an omitted selector chooses the first sheet. Removal uses this lookup too.
    if (idOrName !== undefined) return undefined;
    let first: Worksheet<this> | undefined;
    for (const sheet of this.#sheets.values()) {
      if (!first || sheet.id < first.id) first = sheet;
    }
    return first;
  }

  /** @internal A streaming writer cannot take over the sheets of a document. */
  protected checkDocumentImport(): void {}
  async #load(file: Uint8Array, { budget, password }: WorkbookInput): Promise<this> {
    let input = file;
    // An encrypted package comes in a compound file. A plain one needs no password.
    if (isCompound(file)) {
      const { decryptPackage } = await import('./xlsx/crypto/office.js');
      input = await decryptPackage(file, password, budget);
    }
    const { readXlsx } = await import('./xlsx/reader/load.js');
    const model = await readXlsx(input, budget, this);
    budget.checkpoint();
    this.#publish(model);
    return this;
  }
  #details: ModelDetails = {};
  clearThemes(): void {
    delete this.#details.themes;
  }
  /** The font of cells that report none. It is Calibri 11 in a new workbook and the
   * font of the file after a load. Assign a whole font to change it. An omitted name
   * or size is that of Calibri 11. Column widths count characters of this font, so a
   * larger one widens the columns that applications show. */
  get defaultFont(): Font {
    return this.#details.defaultFont ?? newWorkbookFont;
  }
  set defaultFont(font: Font | null | undefined) {
    if (font == null) delete this.#details.defaultFont;
    else this.#details.defaultFont = checkedDefaultFont(font);
  }
  /** @internal */
  protected get documentModel(): WorkbookModel {
    return workbookModel(this, this.#captureImages('model'), this.#details);
  }
  /** @internal */
  protected set documentModel(input: WorkbookModelInput) {
    this.#publish(restoreWorkbook(this, input));
  }
  #publish(
    model: Omit<ReturnType<typeof restoreWorkbook<this>>, 'details'> & { details?: ModelDetails },
  ): void {
    this.#details = model.details ?? {};
    this.#protection.value = model.workbookProtection ?? null;
    const { created, modified, ...fields } = model.metadata;
    Object.assign(this, fields);
    this.created = created ?? new Date();
    this.modified = modified ?? new Date(this.created);
    this.views = model.views;
    this.calcProperties = model.calcProperties;
    this.properties = { date1904: model.date1904 };
    this.#sheets = model.sheets;
    this.#images = model.images;
    this.#names = model.definedNames;
  }

  readonly csv: Csv<this> = csvAdapter(this, (name) => this.addImportedSheet(name));

  readonly xlsx: Xlsx<this> = xlsxAdapter<this>(this, {
    load: async (...[input, options]) => {
      this.checkDocumentImport();
      const document = new WorkbookInput(options);
      return this.#load(await document.bytes(input), document);
    },
    read: async (source, options) => {
      this.checkDocumentImport();
      const document = new WorkbookInput(options);
      return this.#load(await document.collect(readableInput(source)), document);
    },
    readFile: async (path, options) => {
      this.checkDocumentImport();
      const document = new WorkbookInput(options);
      return this.#load(await document.collect(documentSource(path)), document);
    },
    write: (stream, options) => writeBytes(stream, () => this.xlsx.writeBuffer(options)),
    writeBuffer: async (options): Promise<WrittenBytes> => {
      const settings = writeSettings(options, true);
      // Unawaited protect() calls must reach the file, as they do in ExcelJS.
      for (let pending; (pending = this.holdWorkbookProtection());) await pending;
      for (const sheet of this.registeredWorksheets)
        for (let pending; (pending = sheet.holdProtection());) await pending;
      const images = this.#images;
      const media = images.length ? await this.mediaForExport() : [];
      let file = writeXlsx(this, media, settings);
      if (settings.password) {
        const { encryptPackage } = await import('./xlsx/crypto/office.js');
        file = await encryptPackage(file, settings.password);
      }
      const output = outputBytes(file) as WrittenBytes;
      if (!this.streamingImages) {
        for (const [index, part] of media.entries()) {
          const image = images[index];
          if (image) Reflect.set(image, 'name', part.name);
        }
      }
      return output;
    },
    writeFile: async (path, options) => saveFile(path, await this.xlsx.writeBuffer(options)),
  });
}

// ExcelJS streaming objects store an assigned worksheets array as an unrelated
// field. Keep the registry available through getWorksheet and eachSheet.
export abstract class StreamingWorkbook extends WorkbookBase {
  /** @internal The part names were fixed when the sheet was added. */
  override renumberWorksheet(): never {
    throw new TypeError('A streaming worksheet keeps its ID');
  }
  #assignedSheets: readonly ListedWorksheet[] | undefined;
  override get worksheets(): readonly ListedWorksheet[] {
    return this.#assignedSheets ?? this.registeredWorksheets;
  }
  override set worksheets(value: readonly ListedWorksheet[] | undefined) {
    if (value !== undefined && !Array.isArray(value))
      throw new TypeError('Expected a worksheet list');
    this.#assignedSheets = value;
  }
}

export class Workbook extends WorkbookBase {
  #adjustReferences = false;
  /** Move references as Excel does when rows or columns are inserted or deleted. This
   * covers formulas, rules, names, ranges, pictures and the kept charts and pivot tables of a
   * file. It is off by default, as in ExcelJS. Files and models do not carry it. */
  get adjustReferences(): boolean {
    return this.#adjustReferences;
  }
  set adjustReferences(value: boolean | null | undefined) {
    if (value != null && typeof value !== 'boolean')
      throw new TypeError('Expected a boolean for adjustReferences');
    this.#adjustReferences = value ?? false;
  }
  /** @internal */
  override get movesReferences(): boolean {
    return this.#adjustReferences;
  }

  override get worksheets(): readonly Worksheet<this>[] {
    return this.registeredWorksheets;
  }

  override get model(): WorkbookModel {
    return this.documentModel;
  }
  override set model(input: WorkbookModelInput) {
    this.documentModel = input;
  }
}
