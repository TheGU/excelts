import { byteView } from '../core/bytes.js';
import {
  createWorksheetBuffer,
  encodeStreamText,
  scheduleStreamEvent,
  type createSpool,
} from '#file';
import type { ByteSink } from '../platform/streams.js';
import { WorksheetPipes } from './worksheet-pipes.js';
import type { AddedChart, Chart } from '../core/chart.js';
import type { AddedShape, Shape } from '../core/shape.js';
import type { Row } from '../core/row.js';
import { looseFlag } from '../core/loose.js';
import type { CellStyle } from '../core/style.js';
import type { WorkbookWriter } from './writer.js';
import type { WorksheetView } from '../core/views.js';
import type { Range } from '../core/range.js';
import { prepareSheetProperties, type WorksheetProperties } from '../core/properties.js';
import { Worksheet } from '../core/worksheet.js';
import { promised } from '../promise.js';
import { spreadsheet } from '../xlsx/xml.js';
import { Budget, invalid } from '../xlsx/reader/budget.js';
import { readFlag, type XmlNode } from '../xlsx/reader/node.js';
import { index, rowDecoder } from '../xlsx/reader/sheet.js';
import { xmlDecoder } from '../xlsx/reader/xml.js';
import { StreamEvents } from './reader-events.js';

interface FragmentTarget {
  sheet: Worksheet;
  styles: readonly CellStyle[];
  commit(row: Row): void;
  spool: ReturnType<typeof createSpool>;
}

type Chunk = string | Uint8Array | ArrayBuffer;
type EncodingLabel =
  | 'utf8'
  | 'utf-8'
  | 'base64'
  | 'base64url'
  | 'hex'
  | 'ascii'
  | 'binary'
  | 'latin1'
  | 'ucs2'
  | 'ucs-2'
  | 'utf16le'
  | 'utf-16le';
type RowEncoding = EncodingLabel | Uppercase<EncodingLabel>;
type Events = { zipped: void; finish: void; close: void; error: Error };
const encode = new TextEncoder();
const open = encode.encode(`<sheetData xmlns="${spreadsheet}">`);
const close = encode.encode('</sheetData>');
const tagEnd = '>'.charCodeAt(0);

function chunkBytes(chunk: Chunk, budget: Budget, encoding: RowEncoding = 'utf8') {
  if (typeof chunk === 'string') {
    // Hex needs two characters per byte. Bound the source as well as the
    // decoded size, even for a string consisting entirely of Base64 whitespace.
    budget.check('maxInputBytes', Math.ceil(chunk.length / 2));
    if (typeof encoding === 'string' && /^utf-?8$/i.test(encoding) && !chunk.isWellFormed())
      invalid('XML');
    return encodeStreamText(chunk, encoding, (size) => budget.check('maxInputBytes', size));
  }
  const bytes = byteView(chunk);
  if (!bytes) throw new TypeError('Expected UTF-8 worksheet rows');
  return bytes;
}

// The reader skips what the model cannot hold. In a fragment for export that
// would silently lose the caller's data.
const content = new Map([
  ['row', ['c']],
  ['c', ['f', 'v', 'is']],
  ['is', ['t', 'r', 'rPh', 'phoneticPr']],
  ['r', ['t', 'rPr']],
]);

function checkNode(node: XmlNode, parent: XmlNode) {
  if (node.uri !== spreadsheet) invalid('UNSUPPORTED');
  if (content.get(parent.name)?.includes(node.name) === false) invalid('UNSUPPORTED');
  if (node.name === 'f' && node.attrs.t === 'dataTable') invalid('UNSUPPORTED');
}

function checkRow(row: Row, { ht, hidden, outlineLevel }: XmlNode['attrs']): Row {
  if (ht !== undefined && row.height !== Number(ht)) invalid();
  if (hidden !== undefined && row.hidden !== readFlag(hidden)) invalid();
  if (outlineLevel !== undefined && row.outlineLevel !== Number(outlineLevel)) invalid();
  return row;
}

// Only keep a parser across writes while a fragment is unfinished. SAX and
// TextDecoder own the partial token and UTF-8 state. Raw XML never enters the spool.
function rowFragments({ sheet, styles, commit }: FragmentTarget) {
  // One write stays in memory as a whole. Callers can split their rows at any byte.
  const budget = new Budget({
    limits: { maxInputBytes: 64 * 1024 * 1024, maxTagLength: 65_536 },
  });
  const rows = rowDecoder(sheet, {
    budget,
    styles,
    indexes: true,
    strict: true,
    strings: [],
    date1904: sheet.workbook.properties.date1904,
  });
  const parser = xmlDecoder(budget, (node, parent, section) => {
    checkNode(node, parent);
    if (node.name === 'c' && parent.name === 'row') budget.take('maxCells');
    if (node !== section) return false;
    if (node.name !== 'row' || node.text.trim()) invalid('UNSUPPORTED');
    budget.take('maxRows');
    if (index(node.attrs.r) <= sheet.rowCount)
      throw new RangeError('Expected an increasing worksheet row number');
    commit(checkRow(rows.row(node), node.attrs));
    return true;
  });
  parser.write(open);
  budget.pause();
  return {
    budget,
    write(bytes: Uint8Array) {
      budget.resume();
      budget.take('maxInputBytes', bytes.byteLength);
      for (let i = 0; i < bytes.length; i += 4096) parser.write(bytes.subarray(i, i + 4096));
      parser.checkFragment();
      budget.pause();
      // A trailing UTF-8 prefix can be held by TextDecoder without advancing
      // the XML parser. Require the actual closing byte as well.
      return bytes.at(-1) === tagEnd && parser.atChildBoundary;
    },
    finish() {
      parser.write(close);
      if (parser.finish().text.trim()) invalid('XML');
    },
  };
}

function whitespace(byte: number) {
  return byte === 32 || byte === 9 || byte === 10 || byte === 13;
}

type Fragments = ReturnType<typeof rowFragments>;

function appendRows(
  target: FragmentTarget,
  bytes: Uint8Array,
  input: Fragments,
  continuing: boolean,
): Fragments | undefined {
  let offset = 0;
  // A continuation can finish one fragment and start another. End the old
  // budget at the first complete row so overlapping writes do not accumulate
  // an entire worksheet under one deadline.
  if (continuing) {
    while (offset < bytes.length) {
      const next = bytes.indexOf(tagEnd, offset);
      const end = next === -1 ? bytes.length : next + 1;
      const complete = input.write(bytes.subarray(offset, end));
      offset = end;
      if (complete) {
        input.finish();
        continuing = false;
        break;
      }
    }
    if (continuing) return input;
  }
  if (offset === bytes.length) return undefined;
  let end = bytes.length;
  while (end > offset && whitespace(bytes[end - 1]!)) end--;
  const current = offset ? rowFragments(target) : input;
  const complete = end === offset || current.write(bytes.subarray(offset, end));
  // Feed trailing whitespace too. It counts toward text limits and can
  // belong to an unfinished inline string.
  if (end < bytes.length) current.write(bytes.subarray(end));
  if (!complete) return current;
  current.finish();
  return undefined;
}

/** A row fragment stream with non-consuming byte snapshots. Worksheet completion is separate from ZIP delivery. */
export class WorksheetStream extends StreamEvents<Events> {
  #target: FragmentTarget | undefined;
  readonly #buffer = createWorksheetBuffer();
  readonly #pipes = new WorksheetPipes();
  // Where the window begins in the worksheet part. The archive takes only the
  // bytes before it, so a new pipe never starts behind the archive. A raw
  // fragment can differ in length from its rows, but not move this back.
  #start = 0;
  #advance(incoming = 0) {
    const size = (this.#target?.spool.size ?? 0) + incoming;
    return (this.#start = Math.max(this.#start, size - this.#buffer.length));
  }
  /** Subscribe to uncompressed worksheet XML as the archive receives it. */
  pipe(destination: ByteSink): void {
    if (this.#closed) throw new Error('Worksheet stream is closed');
    if (destination instanceof WorksheetStream || destination === this.primary)
      throw new TypeError('Expected a separate writable destination');
    this.#pipes.attach(destination, this.#start, this.abort);
  }
  /** Detach a specific destination without ending it. */
  unpipe(destination?: ByteSink): void {
    if (destination !== undefined) this.#pipes.detach(destination);
  }
  get bufSize() {
    return this.#buffer.bufSize;
  }
  get batch() {
    return true;
  }
  /** Detached worksheet bytes, including any incomplete fragment, or null after flush. */
  toBuffer(): Uint8Array | null {
    return this.#buffer.snapshot();
  }
  /** Consume observed bytes only. An omitted or zero size drains the window. */
  read(size?: number): Uint8Array {
    const bytes = this.#buffer.read(size);
    this.#target?.spool.release(this.#advance());
    return bytes;
  }
  /** @internal */
  bindRows(
    styles: readonly CellStyle[],
    spool: FragmentTarget['spool'],
    commit: (row: Row) => void,
  ) {
    if (this.#closed || this.#target) throw new Error('Stream already bound');
    this.#target = { sheet: this.sheet, styles, commit, spool };
    return {
      /** Add generated XML to the window and the spool. */
      append: (xml: string) => {
        const bytes = this.#buffer.append(xml, this.#corked);
        spool.append(bytes, this.#advance(bytes.length));
      },
      pipes: this.#pipes,
    };
  }
  #pending: Fragments | undefined;
  #closed = false;
  #paused = true;
  #corked = false;
  #encoding: string | null = null;
  /** @internal */
  constructor(
    private readonly sheet: Worksheet,
    private readonly primary: ByteSink,
    private readonly abort: (error: unknown) => void,
  ) {
    super();
  }
  // As in ExcelJS, a corked sheet holds back its bytes from the archive.
  get corked() {
    return this.#corked;
  }
  cork() {
    this.#corked = true;
  }
  uncork() {
    this.#corked = false;
    this.#buffer.clear();
    this.#target?.spool.release(this.#advance());
  }
  get encoding() {
    return this.#encoding;
  }
  setEncoding(encoding: string | null) {
    // The output label is independent of each fragment's input encoding.
    this.#encoding = encoding;
  }
  /** ExcelJS exposes a compatibility flag independent of worksheet commit. */
  get destroyed(): boolean {
    return false;
  }
  set destroyed(_value: boolean) {
    // Assignments are ignored by the ExcelJS worksheet stream.
  }
  /** Notify stream listeners. Use WorkbookWriter.abort() to cancel the export. */
  destroy(error?: Error | null, callback?: (error: Error | null) => void): this {
    scheduleStreamEvent(() => {
      if (error && !callback) this.emit('error', error);
      this.emit('close');
    });
    callback?.(error ?? null);
    return this;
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
  #append(chunk: Chunk, encoding?: RowEncoding) {
    if (this.#closed) throw new Error('Worksheet stream is closed');
    try {
      // Decoded rows call the normal row commit hook synchronously. Remove
      // the decoder from the pending slot until that write has returned.
      const pending = this.#pending;
      this.#pending = undefined;
      if (!this.#target) throw new Error('Missing streaming worksheet');
      const input = pending ?? rowFragments(this.#target);
      const bytes = chunkBytes(chunk, input.budget, encoding);
      input.budget.check('maxInputBytes', bytes.length);
      // Observe the write as one unit before closing a fragment can flush
      // older ordinary rows. Failure discards the entire observation buffer.
      this.#buffer.append(bytes, this.#corked);
      this.#pending = appendRows(this.#target, bytes, input, pending !== undefined);
      this.#target?.spool.release(this.#advance());
    } catch (error) {
      this.abort(error);
      throw error;
    }
  }
  readonly write = promised(async (chunk: Chunk, encoding?: RowEncoding) => {
    this.#append(chunk, encoding);
    return true;
  });
  end(chunk?: Chunk, encoding?: RowEncoding) {
    if (chunk !== undefined) this.#append(chunk, encoding);
    if (!this.#closed) this.sheet.commit();
  }
  /** @internal Validate pending input before the writer seals any rows. */
  finishRows() {
    this.#pending?.finish();
    this.#pending = undefined;
  }
  /** @internal */
  close(committed: boolean) {
    if (this.#closed) return;
    this.#closed = true;
    this.#buffer.clear();
    this.#target = undefined;
    this.#pending = undefined;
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

export class WorksheetWriter<
  Owner extends WorkbookWriter = WorkbookWriter,
> extends Worksheet<Owner> {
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
    const flag = looseFlag(value) ?? false;
    if (typeof flag !== 'boolean') throw new TypeError('Invalid worksheet useSharedStrings option');
    this.#useSharedStrings = flag;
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
  constructor(owner: Owner, id: number, name: string, properties?: Partial<WorksheetProperties>) {
    super(owner, id, name);
    const { live, captured } = prepareSheetProperties(properties ?? undefined);
    this.properties = live;
    this.#openingProperties = captured;
    this.#stream = new WorksheetStream(this, owner.stream, (error) => owner.abort(error));
  }
  override destroy(): never {
    throw new Error('Invalid Operation: destroy');
  }
  // The end of the sheet names its drawing and tables, so both sets are final.
  #checkUncommitted() {
    if (this.committed) throw new Error('Worksheet already committed');
  }
  override addImage(...args: Parameters<Worksheet['addImage']>): void {
    this.#checkUncommitted();
    super.addImage(...args);
  }
  override removeImage(...args: Parameters<Worksheet['removeImage']>): boolean {
    this.#checkUncommitted();
    return super.removeImage(...args);
  }
  override addChart(...args: Parameters<Worksheet['addChart']>): AddedChart {
    this.#checkUncommitted();
    return super.addChart(...args);
  }
  override removeChart(chart: Chart): boolean {
    this.#checkUncommitted();
    return super.removeChart(chart);
  }
  override addShape(...args: Parameters<Worksheet['addShape']>): AddedShape {
    this.#checkUncommitted();
    return super.addShape(...args);
  }
  override removeShape(shape: Shape): boolean {
    this.#checkUncommitted();
    return super.removeShape(shape);
  }
  // The rows with the field names can be gone from memory.
  override addPivotTable(..._args: Parameters<Worksheet['addPivotTable']>): never {
    throw new Error('A streaming worksheet cannot hold a pivot table');
  }
  override loadPivotTables(pivots: Parameters<Worksheet['loadPivotTables']>[0]): void {
    if (pivots.length) this.addPivotTable(pivots[0]!);
  }
  override removeTable(name: string): void {
    this.#checkUncommitted();
    super.removeTable(name);
  }
  override getBackgroundImageId(): number | undefined {
    return this.backgroundForExport();
  }
  get stream() {
    return this.#stream;
  }
}
