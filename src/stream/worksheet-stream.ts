import type { WorkbookWriter } from './writer.js';
import type { WorksheetView } from '../core/views.js';
import type { Range } from '../core/range.js';
import { prepareSheetProperties, type WorksheetProperties } from '../core/properties.js';
import { Worksheet } from '../core/worksheet.js';
import { promised } from '../promise.js';
import { spreadsheet } from '../xlsx/xml.js';
import { Budget, invalid } from '../xlsx/reader/budget.js';
import { index, rowDecoder } from '../xlsx/reader/sheet.js';
import { xmlDecoder } from '../xlsx/reader/xml.js';
import { StreamEvents } from './reader-events.js';

type Chunk = string | Uint8Array | ArrayBuffer;
type Events = { zipped: void; finish: void };
const encode = new TextEncoder();
const open = encode.encode(`<sheetData xmlns="${spreadsheet}">`);
const close = encode.encode('</sheetData>');

// Keep raw markup out of the spool. Each complete fragment goes through the
// ordinary XLSX row decoder, then the normal commit and row release path.
function appendRows(sheet: Worksheet, chunk: Chunk) {
  const budget = new Budget();
  if (typeof chunk === 'string') {
    budget.check('maxInputBytes', chunk.length);
    if (!chunk.isWellFormed()) invalid('XML');
  }
  const bytes =
    typeof chunk === 'string'
      ? encode.encode(chunk)
      : chunk instanceof ArrayBuffer
        ? new Uint8Array(chunk)
        : chunk;
  if (!(bytes instanceof Uint8Array)) throw new TypeError('Expected UTF-8 worksheet rows');
  budget.check('maxInputBytes', bytes.byteLength);
  const rows = rowDecoder(sheet, {
    budget,
    styles: [],
    strings: [],
    date1904: sheet.workbook.properties.date1904,
  });
  const parser = xmlDecoder(budget, (node, parent, section) => {
    if (node.uri !== spreadsheet) invalid('UNSUPPORTED');
    if (node.name === 'c' && parent.name === 'row') budget.take('maxCells');
    if (node !== section) return false;
    if (node.name !== 'row' || node.text.trim()) invalid('UNSUPPORTED');
    budget.take('maxRows');
    if (index(node.attrs.r) <= sheet.rowCount)
      throw new RangeError('Expected an increasing worksheet row number');
    rows.row(node).commit();
    return true;
  });
  parser.write(open);
  for (let i = 0; i < bytes.length; i += 4096) parser.write(bytes.subarray(i, i + 4096));
  parser.write(close);
  if (parser.finish().text.trim()) invalid('XML');
}

/** A write-only row fragment stream. Worksheet completion is separate from ZIP delivery. */
export class WorksheetStream extends StreamEvents<Events> {
  #closed = false;
  #paused = true;
  /** @internal */
  constructor(
    private readonly sheet: Worksheet,
    private readonly abort: (error: unknown) => void,
  ) {
    super();
  }
  get paused() {
    return this.#paused;
  }
  pause() {
    this.#paused = true;
  }
  resume() {
    this.#paused = false;
  }
  isPaused() {
    return this.#paused;
  }
  #append(chunk: Chunk) {
    if (this.#closed) throw new Error('Worksheet stream is closed');
    try {
      appendRows(this.sheet, chunk);
    } catch (error) {
      this.abort(error);
      throw error;
    }
  }
  readonly write = promised(async (chunk: Chunk) => {
    this.#append(chunk);
    return true;
  });
  end(chunk?: Chunk) {
    if (chunk !== undefined) this.#append(chunk);
    if (!this.#closed) this.sheet.commit();
  }
  /** @internal */
  close(committed: boolean) {
    if (this.#closed) return;
    this.#closed = true;
    if (committed) {
      this.emit('zipped');
      this.emit('finish');
    }
  }
}

/** @internal Shared formulas written before the remaining rows. */
export interface CommittedGroup {
  readonly formula: string;
  readonly range: Range;
  readonly index: number;
  readonly declared: true;
}

/** @internal Only the spool updates these flags. No row handles are retained. */
export interface SheetProgress {
  startedData: boolean;
  hasComments: boolean;
  committed: boolean;
  rId?: string;
}

export class WorksheetWriter extends Worksheet {
  #groups?: ReadonlyMap<string, CommittedGroup>;
  #progress?: Readonly<SheetProgress>;
  // The opening header is fixed before any rows are written, even on an empty sheet.
  readonly #openingProperties: WorksheetProperties;
  /** @internal */
  override get propertiesForExport() {
    return this.#openingProperties;
  }
  #openingViews: readonly WorksheetView[] = [];
  override get views(): WorksheetView[] {
    return super.views;
  }
  /** @internal */
  override replaceViews(views: readonly WorksheetView[]) {
    const snapshot = super.replaceViews(views);
    if (!this.#progress) this.#openingViews = snapshot;
    return snapshot;
  }
  /** @internal */
  override get viewsForExport() {
    return this.#openingViews;
  }

  #useSharedStrings = false;
  get useSharedStrings() {
    return this.#useSharedStrings;
  }
  set useSharedStrings(value: boolean) {
    if (typeof value !== 'boolean')
      throw new TypeError('Invalid worksheet useSharedStrings option');
    this.#useSharedStrings = value;
  }
  get conditionalFormatting(): Worksheet['conditionalFormattings'] {
    return this.conditionalFormattings;
  }
  set conditionalFormatting(groups: Worksheet['conditionalFormattings']) {
    this.conditionalFormattings = groups;
  }
  get rId() {
    return this.#progress?.rId;
  }
  get startedData() {
    return this.#progress?.startedData ?? false;
  }
  get hasComments() {
    return this.#progress?.hasComments ?? false;
  }
  get committed() {
    return this.#progress?.committed ?? false;
  }
  /** @internal */
  bindWriter(groups: ReadonlyMap<string, CommittedGroup>, progress: Readonly<SheetProgress>) {
    this.#groups = groups;
    this.#progress = progress;
  }
  /** @internal */
  override formulaSource(address: string) {
    const master = this.#groups?.get(address);
    return master
      ? { formula: master.formula, row: master.range.top, col: master.range.left }
      : super.formulaSource(address);
  }

  readonly #stream: WorksheetStream;
  constructor(
    owner: WorkbookWriter,
    id: number,
    name: string,
    properties?: Partial<WorksheetProperties>,
  ) {
    super(owner, id, name);
    const { live, captured } = prepareSheetProperties(properties);
    this.properties = live;
    this.#openingProperties = captured;
    this.#stream = new WorksheetStream(this, (error) => owner.abort(error));
  }
  override getBackgroundImageId(): number | undefined {
    return this.backgroundForExport();
  }
  get stream() {
    return this.#stream;
  }
}
