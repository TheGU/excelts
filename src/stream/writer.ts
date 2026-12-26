/// <reference lib="esnext.disposable" preserve="true" />
import { strToU8 } from 'fflate';
import { dateTime } from '../core/date.js';
import { looseFlag } from '../core/loose.js';
import { WorksheetWriter, type CommittedGroup, type SheetProgress } from './worksheet-stream.js';
import { adapt } from '../promise.js';
import { createOutput, createSpool, nextTurn } from '#file';
import { StreamingWorkbook, Workbook, type AddWorksheetOptions } from '../workbook.js';
import type { WorkbookModel, WorkbookModelInput } from '../workbook-model.js';
import type { ByteSink, WebSink } from '../platform/streams.js';
import type { Image, ImagePart } from '../core/image.js';
import { isFormulaFollower, isFormulaMaster, type CellFormulaValue } from '../core/value.js';
import type { Cell } from '../core/cell.js';
import type { Row } from '../core/row.js';
import type { Color } from '../core/style.js';
import type { Worksheet } from '../core/worksheet.js';
import { Range } from '../core/range.js';
import { streamLabels } from '../xlsx/metadata.js';
import { protectionXml } from '../xlsx/protection.js';
import { Styles } from '../xlsx/styles.js';
import {
  checkImplicitStyleLimit,
  defaultImplicitStyleLimit,
  refusePassword,
} from '../xlsx/write-options.js';
import { invalid } from '../xlsx/reader/budget.js';
import { SharedStrings } from '../xlsx/shared-strings.js';
import { CellImages } from '../xlsx/cell-images.js';
import {
  captureSheetSettings,
  columnsXml,
  projectedRows,
  rowXml,
  worksheetEnd,
  worksheetPreamble,
} from '../xlsx/worksheet.js';
import { readOnlyView } from '../core/collection-view.js';
import { officeTheme } from '../xlsx/office-theme.js';
import {
  commentReference,
  sheetReferences,
  startPackage,
  packageParts,
  type StagedRows,
} from '../xlsx/write.js';
import { WorkbookArchive } from './writer-archive.js';
import { zipArchive, zipOptions, type ArchiverZipOptions, type Part } from './zip.js';

export interface WorkbookWriterOptions<Sink extends ByteSink | WebSink = ByteSink> {
  /** A Node writable or a web WritableStream. The browser takes the latter. */
  stream?: Sink;
  filename?: string;
  useStyles?: boolean;
  /** Workbook-wide budget for generated cell styles, across all commits. */
  maxImplicitStyleCells?: number;
  useSharedStrings?: boolean;
  /** Give linked cells without a font the built-in cell style Hyperlink. */
  linkStyle?: boolean;
}
export interface WorkbookStreamWriterOptions<
  Sink extends ByteSink | WebSink = ByteSink,
> extends WorkbookWriterOptions<Sink> {
  creator?: string;
  lastModifiedBy?: string;
  created?: Date;
  modified?: Date;
  lastPrinted?: Date;
  zip?: Partial<ArchiverZipOptions>;
  signal?: AbortSignal;
}

interface OutputListener {
  (event: 'data', listener: (chunk: Uint8Array) => void): unknown;
  (event: 'error', listener: (error: Error) => void): unknown;
  (event: string, listener: (...args: unknown[]) => void): unknown;
}

interface WorkbookOutput extends ByteSink {
  readonly bufSize?: number;
  readonly batch?: boolean;
  readonly corked?: boolean;
  cork?: () => void;
  uncork?: () => void;
  readonly encoding?: string | null;
  setEncoding?: (encoding: string | null) => void;
  readonly paused?: boolean;
  isPaused?: () => boolean;
  pause?: () => void;
  resume?: () => void;
  on?: OutputListener;
  prependListener?: OutputListener;
  once: OutputListener;
  removeListener: OutputListener;
  /** Memory writer only. Zero or an omitted size consumes all currently buffered bytes. */
  read?: (size?: number) => Uint8Array;
  /** A copy of unread memory output, or null when no buffer is retained. */
  toBuffer?: () => Uint8Array | null;
  pipe?: <T extends ByteSink>(destination: T, options?: { end?: boolean }) => T;
  unpipe?: (destination?: ByteSink) => unknown;
  /** Memory writer only. Consumes the ZIP while it is written, also as a pipeline source. */
  [Symbol.asyncIterator]?: () => AsyncIterator<Uint8Array>;
}

interface WriterSheetOptions extends AddWorksheetOptions {
  useSharedStrings?: boolean;
  /** @deprecated Use properties.tabColor. */
  tabColor?: Color;
}

class SheetRows implements StagedRows {
  readonly spool = createSpool();
  readonly notes: StagedRows['notes'] = [];
  readonly context: StagedRows['context'];
  readonly #groups = new Map<string, CommittedGroup>();
  readonly #progress: SheetProgress = { startedData: false, hasComments: false, committed: false };
  #closed = false;
  #disposed = false;
  background: StagedRows['background'];
  #end = '';
  readonly #initialFit: boolean;
  readonly #observer: ReturnType<WorksheetWriter['stream']['bindRows']>;
  relationshipId?: string;
  #fragment: { row: Row; stringCount: number } | undefined;
  #protection: NonNullable<ReturnType<Worksheet['holdProtection']>> | Worksheet['sheetProtection'] =
    null;
  publishRelationship() {
    if (this.relationshipId !== undefined) this.#progress.rId = this.relationshipId;
  }
  constructor(
    readonly sheet: WorksheetWriter,
    private readonly strings: SharedStrings,
    styles: Styles,
    pictures: CellImages,
    private readonly registerComments: () => void,
  ) {
    this.#initialFit = sheet.pageSetup.fitToPage ?? false;
    sheet.bindWriter(this.#groups, this.#progress);
    this.#observer = sheet.stream.bindRows(styles.registeredModels, this.spool, (row) => {
      // Validate against the registry as it stood when the fragment closed,
      // before flushing any older pending rows can add strings.
      this.#fragment = { row, stringCount: strings.count };
      try {
        row.commit();
      } finally {
        this.#fragment = undefined;
      }
    });
    this.#observer.append(worksheetPreamble(sheet, this.#initialFit));
    this.context = {
      strings: undefined,
      styles,
      pictures,
      links: [],
      relationships: [],
      uses: {},
      date1904: sheet.workbook.properties.date1904,
      tableIds: [],
      drawingId: undefined,
      legacyId: undefined,
      backgroundId: undefined,
    };
  }
  commit(through?: Row) {
    if (this.#closed) return;
    const { sheet } = this;
    sheet.stream.finishRows();
    // A commit also flushes earlier pending rows under the current setting.
    this.context.strings = sheet.useSharedStrings ? this.strings : undefined;
    for (const item of projectedRows(
      sheet,
      sheet.allocatedRows(),
      this.context.styles,
      false,
      through?.number,
    )) {
      const { row, number } = item;
      const opening = this.#progress.startedData
        ? ''
        : columnsXml(sheet, this.context.styles) + '<sheetData>';
      const fragment = this.#fragment?.row === row ? this.#fragment : undefined;
      for (const cell of row?.allocatedCells() ?? []) {
        const noteSnapshot = cell.noteSnapshot;
        if (noteSnapshot !== undefined) {
          const { row, col, address, noteAuthor } = cell;
          this.notes.push({ row, col, address, noteSnapshot, noteAuthor });
        }
        if (cell.master !== cell) continue;
        const value = cell.value;
        if (!value || typeof value !== 'object') continue;
        if (fragment && 'sharedString' in value && value.sharedString >= fragment.stringCount)
          invalid();
        if (isFormulaFollower(value)) {
          if (!this.#groups.get(value.sharedFormula)?.range.containsEx(cell))
            this.#shareWithinRow(cell, value.sharedFormula);
        } else if (isFormulaMaster(value) && value.ref) {
          const range = Range.parse(value.ref);
          // Later rows cannot change a committed master. Without a share type
          // declare the group now, and ignore a range that starts elsewhere.
          if (range.tl !== cell.address) {
            if (value.shareType) throw new Error('Invalid formula master');
          } else if (value.shareType !== 'array')
            this.#groups.set(cell.address, {
              formula: value.formula,
              range,
              declared: true,
              index: this.#groups.size,
            });
          else if (range.bottom > cell.row) sheet.keepArray(range);
        }
      }
      // A commit may also flush ordinary rows. Only this validated fragment
      // may refer to the output registry by index.
      const context = fragment
        ? { ...this.context, registeredStringCount: fragment.stringCount }
        : this.context;
      const xml = opening + rowXml(item, context, this.#groups);
      // Fragment writes expose their original bytes, including partial tokens.
      // Only generated rows need mirroring there.
      if (fragment) this.spool.append(xml);
      else this.#observer.append(xml);
      this.#progress.startedData = true;
      if (!this.#progress.hasComments && this.notes.length) {
        this.#progress.hasComments = true;
        this.registerComments();
      }
      sheet.releaseThrough(number);
    }
    if (!through) {
      this.#groups.clear();
      const captured = captureSheetSettings(sheet, this.context, this.#initialFit);
      this.background = captured.background;
      Object.assign(
        this.context,
        sheetReferences(
          sheet,
          this.context.relationships.length,
          this.background !== undefined,
          this.notes.length > 0,
        ),
      );
      this.#end = worksheetEnd(sheet, this.context, captured);
      // A password requested before the commit can still be hashing.
      this.#protection = sheet.holdProtection() ?? sheet.sheetProtection;
      sheet.closeRows();
      this.#closed = true;
      this.#progress.committed = true;
      this.sheet.stream.close(true);
      if (!this.#progress.startedData) this.spool.append('<sheetData>');
      this.spool.end();
    }
  }
  // A master in the row being committed is not written yet, so its group can
  // still grow to cover this follower.
  #shareWithinRow(cell: Cell, address: string) {
    const { origin } = this.sheet.checkedFormulaMaster(cell, address);
    const { formula, shareType } = origin.value as CellFormulaValue;
    if (origin.row !== cell.row || shareType)
      throw new Error('Declare the shared formula range before committing its followers');
    const group = this.#groups.get(address);
    const right = Math.max(cell.col, group?.range.right ?? 0);
    this.#groups.set(address, {
      formula,
      range: new Range(origin.row, origin.col, group?.range.bottom ?? origin.row, right),
      declared: true,
      index: group?.index ?? this.#groups.size,
    });
  }
  async *#chunks() {
    yield* this.spool.read();
    if (this.#disposed) return;
    yield strToU8('</sheetData>' + protectionXml(await this.#protection) + this.#end);
  }
  /** Wait for the first block. A sheet that was removed before then has no part. */
  async part(): Promise<Part | undefined> {
    const chunks = this.#chunks();
    const first = await chunks.next();
    if (first.done) return undefined;
    async function* body() {
      yield first.value!;
      yield* chunks;
    }
    return {
      name: `xl/worksheets/sheet${this.sheet.id}.xml`,
      body: this.#observer.pipes.forward(body()),
    };
  }
  dispose(error?: Error) {
    this.#disposed = true;
    this.#observer.pipes.dispose(error);
    this.#groups.clear();
    this.#closed = true;
    this.sheet.stream.close(false);
    this.sheet.closeRows(error);
    this.spool.dispose();
  }
}

export class WorkbookWriter extends StreamingWorkbook {
  readonly #output: ReturnType<typeof createOutput>;
  readonly #styles: Styles;
  readonly #strings = new SharedStrings();
  readonly #pictures = new CellImages();
  readonly #beforeRegistration = () => {
    this.#cancel.signal.throwIfAborted();
    if (this.#started) throw new Error('Workbook already finalized');
  };
  readonly #stringView = this.#strings.view(this.#beforeRegistration);
  readonly #styleView: ReturnType<Styles['view']>;
  get styles() {
    return this.#styleView;
  }
  readonly #commentRefs: ReturnType<typeof commentReference>[] = [];
  readonly #commentView = readOnlyView(this.#commentRefs);
  get sharedStrings() {
    return this.#stringView;
  }
  get commentRefs() {
    return this.#commentView;
  }
  #useSharedStrings: boolean;
  get useSharedStrings() {
    return this.#useSharedStrings;
  }
  set useSharedStrings(value: boolean) {
    const flag = looseFlag(value) ?? false;
    if (typeof flag !== 'boolean') throw new TypeError('Invalid workbook useSharedStrings option');
    this.#useSharedStrings = flag;
  }
  readonly #sheets = new Map<number, SheetRows>();
  #assignedModel: WorkbookModel | undefined;

  override get model(): WorkbookModel {
    return this.#assignedModel ? structuredClone(this.#assignedModel) : this.documentModel;
  }
  override set model(input: WorkbookModelInput) {
    // ExcelJS stores writer.model separately from the live worksheets. A
    // document sheet cannot replace the owner of a pending or spooled row.
    const draft = new Workbook();
    draft.model = input;
    const snapshot = draft.model;
    if (
      !this.#started &&
      !this.#sheets.size &&
      !this.#media.length &&
      !snapshot.worksheets.length
    ) {
      // Preserve the ExcelTS setup path for themes and workbook-scoped names.
      this.documentModel = snapshot;
      this.#assignedModel = undefined;
    } else {
      this.#assignedModel = snapshot;
    }
  }

  readonly #archive: ReturnType<typeof WorkbookArchive.create>;
  get zip() {
    return this.#archive.view;
  }
  readonly #zip: ReturnType<typeof zipOptions>;
  readonly #package: ReturnType<typeof zipArchive>;
  // The archive takes one part after another in the order they were queued. A
  // failed part aborts the writer and the chain skips the rest, so it never rejects.
  #queue: Promise<void>;
  #queued = 0;
  #written = 0;
  #enqueue(next: () => Promise<Part | undefined>) {
    this.#queue = this.#queue.then(async () => {
      const { signal } = this.#cancel;
      if (signal.aborted) return;
      try {
        const part = await next();
        if (!part) return;
        await this.#package.add(part);
        const total = this.#queued + this.#sheets.size;
        this.#archive.part(part, ++this.#written, total, this.#zip.store);
      } catch (error) {
        this.abort(error);
      }
    });
  }
  #send(part: Part) {
    this.#queued++;
    this.#enqueue(async () => part);
  }
  readonly #startup: ReturnType<typeof startPackage>;
  readonly #ready: Promise<[void, void]>;
  #defaultTheme: string | undefined = officeTheme;
  get zipOptions() {
    return this.#zip.settings;
  }
  get promise() {
    return this.#ready;
  }
  override clearThemes() {
    this.#defaultTheme = undefined;
    super.clearThemes();
  }
  readonly #signal: AbortSignal | undefined;
  readonly #cancel = new AbortController();
  #completion: Promise<void> | undefined;
  #parts: Promise<Map<string, Uint8Array>> | undefined;
  readonly #media: ImagePart[] = [];
  #pendingMedia: Promise<void> = Promise.resolve();
  #done = false;
  #started = false;
  readonly #abort = () => this.abort(this.#signal?.reason);
  constructor(options: WorkbookStreamWriterOptions<ByteSink | WebSink> = {}) {
    super();
    // As in ExcelJS, null options are no options.
    options ??= {};
    // Not in the options type. Refuse it before any output exists.
    if ('password' in options) refusePassword(options.password);
    const { creator, lastModifiedBy, created, modified, lastPrinted } = options;
    // As in ExcelJS, any false value takes the default name.
    for (const name of [creator, lastModifiedBy] as unknown[])
      if (
        name &&
        !(typeof name === 'string' && name.isWellFormed()) &&
        !Number.isFinite(name) &&
        name !== true
      )
        throw new TypeError('Invalid metadata author');
    for (const date of [created, modified, lastPrinted])
      if (date != null && !Number.isFinite(dateTime(date)))
        throw new RangeError('Invalid metadata date');
    Object.assign(this, streamLabels);
    this.creator = creator || 'ExcelJS';
    this.lastModifiedBy = lastModifiedBy || 'ExcelJS';
    this.created = created ?? this.created;
    this.modified = modified ?? this.created;
    this.lastPrinted = lastPrinted ?? undefined;
    const { signal } = options;
    const useStyles = looseFlag(options.useStyles) ?? false;
    const useSharedStrings = looseFlag(options.useSharedStrings) ?? false;
    const linkStyle = looseFlag(options.linkStyle) ?? false;
    if (
      typeof useStyles !== 'boolean' ||
      typeof useSharedStrings !== 'boolean' ||
      typeof linkStyle !== 'boolean'
    )
      throw new TypeError('Invalid streaming writer options');
    this.#zip = zipOptions(options.zip ?? undefined);
    this.#signal = signal;
    signal?.throwIfAborted();
    const { maxImplicitStyleCells = defaultImplicitStyleLimit } = options;
    checkImplicitStyleLimit(maxImplicitStyleCells);
    // A lazy fallback path can throw or have side effects. Read it only
    // when the caller did not supply a writable destination.
    const stream = options.stream;
    signal?.throwIfAborted();
    let filename: string | undefined;
    if (stream == null) {
      filename = options.filename || undefined;
      signal?.throwIfAborted();
    }
    this.#styles = new Styles(useStyles, maxImplicitStyleCells, this, true, linkStyle);
    this.#styleView = this.#styles.view(this.#beforeRegistration);
    this.#useSharedStrings = useSharedStrings;
    this.#startup = startPackage(officeTheme);
    this.#ready = adapt(this.#startup.ready);
    this.#output = createOutput(stream, filename, (error) => this.abort(error));
    this.#archive = WorkbookArchive.create(
      this.stream,
      () => this.commit(),
      (reason) => this.abort(reason),
      this.#cancel.signal,
    );
    this.#package = zipArchive(
      this.#zip,
      (chunk) => {
        const copies = this.#archive.write(chunk);
        const primary = this.#output.write(chunk);
        return copies ? Promise.all([primary, copies]).then(() => {}) : primary;
      },
      this.#cancel.signal,
    );
    // Give the caller this turn to attach listeners and archive copies.
    this.#queue = new Promise((resolve) => nextTurn(resolve));
    this.#send({ name: '_rels/.rels', body: this.#startup.parts.get('officeRels')!.bytes });
    signal?.addEventListener('abort', this.#abort, { once: true });
  }
  get stream(): WorkbookOutput {
    // Node listeners receive specific payloads for data and error. The
    // portable sink contract only needs untyped lifecycle listeners.
    return this.#output.stream as WorkbookOutput;
  }
  /** @internal */
  protected override get streamingImages(): boolean {
    return true;
  }
  override addImage(image: Image): number {
    this.#cancel.signal.throwIfAborted();
    if (this.#started) throw new Error('Workbook already finalized');
    return super.addImage(image);
  }
  // Resolve files once, independently of row commits. A later call can append
  // newly registered images without reopening the earlier paths.
  #stageMedia(): Promise<void> {
    return (this.#pendingMedia = this.#pendingMedia.then(async () => {
      const signal = this.#cancel.signal;
      signal.throwIfAborted();
      try {
        const next = await this.mediaForExport(this.#media.length, signal);
        signal.throwIfAborted();
        for (const image of next) this.#media.push(image);
      } catch (error) {
        this.abort(error);
        throw error;
      }
    }));
  }
  addMedia(): Promise<WorkbookArchive[]> {
    if (this.#started) return adapt(Promise.reject(new Error('Workbook already finalized')));
    return adapt(this.#stageMedia().then(() => this.#media.map(() => this.zip)));
  }
  override addWorksheet(
    name?: string,
    options: WriterSheetOptions | Color | string = {},
  ): WorksheetWriter<this> {
    this.#cancel.signal.throwIfAborted();
    if (this.#started) throw new Error('Workbook already finalized');
    let shared = this.#useSharedStrings;
    // As in ExcelJS, null options are no options.
    options ??= {};
    if (typeof options === 'object') {
      if ('useSharedStrings' in options) {
        const { useSharedStrings = shared } = options;
        const flag = looseFlag(useSharedStrings) ?? false;
        if (typeof flag !== 'boolean')
          throw new TypeError('Invalid worksheet useSharedStrings option');
        shared = flag;
      }
      if ('tabColor' in options && options.tabColor !== undefined)
        options = { ...options, properties: { tabColor: options.tabColor, ...options.properties } };
    }
    // Unlike the document workbook, ExcelJS takes the default name here.
    const sheet = this.addSheet(WorksheetWriter<this>, name || undefined, options);
    sheet.useSharedStrings = shared;
    const rows = new SheetRows(sheet, this.#strings, this.#styles, this.#pictures, () => {
      this.#commentRefs.push(commentReference(sheet.id));
    });
    this.#sheets.set(sheet.id, rows);
    this.#enqueue(() => rows.part());
    sheet.onCommit((row) => {
      try {
        this.#cancel.signal.throwIfAborted();
        if (rows.context.date1904 !== this.properties.date1904)
          throw new Error('Set the date system before creating streaming worksheets');
        rows.commit(row);
      } catch (error) {
        this.abort(error);
        throw error;
      }
    });
    return sheet;
  }
  /** @internal */
  protected override addImportedSheet(): never {
    throw new Error('A streaming workbook cannot import CSV. Add its rows to a worksheet instead');
  }
  /** @internal */
  protected override checkDocumentImport(): never {
    throw new Error('A streaming workbook cannot load a document. Load it into a Workbook instead');
  }
  override removeWorksheetEx(sheet: Worksheet): void {
    if (this.#started) throw new Error('Workbook already finalized');
    const rows = this.#sheets.get(sheet.id);
    if (rows?.sheet === sheet) {
      if (rows.spool.started) throw new Error('Worksheet output has already started');
      rows.dispose();
      this.#sheets.delete(sheet.id);
      const { commentName } = commentReference(sheet.id);
      const index = this.#commentRefs.findIndex((ref) => ref.commentName === commentName);
      if (index >= 0) this.#commentRefs.splice(index, 1);
    }
    super.removeWorksheetEx(sheet);
  }
  #cleanup(error?: Error) {
    this.#signal?.removeEventListener('abort', this.#abort);
    for (const rows of this.#sheets.values()) {
      rows.dispose(error);
    }
    this.#parts = undefined;
    this.#media.length = 0;
  }
  abort(reason: unknown = new DOMException('Workbook write aborted', 'AbortError')): void {
    if (this.#done || this.#cancel.signal.aborted) return;
    this.#cancel.abort(reason);
    const error =
      reason instanceof Error ? reason : new Error('Workbook write aborted', { cause: reason });
    this.#output.abort(error);
    this.#cleanup(error);
    this.#archive.fail(error);
  }
  async [Symbol.asyncDispose](): Promise<void> {
    this.abort();
  }
  async #build() {
    this.#cancel.signal.throwIfAborted();
    this.#started = true;
    try {
      for (const sheet of this.registeredWorksheets) {
        const rows = this.#sheets.get(sheet.id);
        if (!rows || !Object.is(rows.sheet, sheet))
          throw new Error('Unexpected streaming worksheet');
        rows.sheet.stream.finishRows();
      }
      for (const sheet of this.registeredWorksheets) sheet.commit();
      // A password requested before the commit can still be hashing.
      for (let pending; (pending = this.holdWorkbookProtection());) await pending;
      await this.#startup.ready;
      await this.#stageMedia();
      this.#cancel.signal.throwIfAborted();
      const parts = packageParts(
        this,
        this.#media,
        this.#styles,
        this.#strings.count ? this.#strings : undefined,
        this.themeForExport ?? this.#defaultTheme,
        this.#sheets,
        this.#startup,
        this.#pictures,
      );
      return new Map(Object.entries(parts));
    } catch (error) {
      this.abort(error);
      throw error;
    }
  }
  // Supplemental part methods seal the worksheet set and queue the named part
  // once. The final commit writes all remaining parts and the ZIP directory.
  #stage(name: string) {
    return adapt(this.#prepare(name));
  }
  async #prepare(name: string) {
    if (this.#completion) throw new Error('Workbook already finalized');
    this.#cancel.signal.throwIfAborted();
    const parts = await (this.#parts ??= this.#build());
    if (name === 'xl/_rels/workbook.xml.rels') this.#publishRelationships();
    this.#sendRemaining(parts, name);
  }
  #sendRemaining(parts: Map<string, Uint8Array>, name: string) {
    const body = parts.get(name);
    if (body && parts.delete(name)) this.#send({ name, body });
  }
  #publishRelationships() {
    for (const rows of this.#sheets.values()) rows.publishRelationship();
  }
  addStyles() {
    return this.#stage('xl/styles.xml');
  }
  addThemes() {
    return this.#stage('xl/theme/theme1.xml');
  }
  addOfficeRels() {
    return this.#stage('_rels/.rels');
  }
  addContentTypes() {
    return this.#stage('[Content_Types].xml');
  }
  addApp() {
    return this.#stage('docProps/app.xml');
  }
  addCore() {
    return this.#stage('docProps/core.xml');
  }
  addSharedStrings() {
    return this.#stage('xl/sharedStrings.xml');
  }
  addWorkbookRels() {
    return this.#stage('xl/_rels/workbook.xml.rels');
  }
  addWorkbook() {
    return this.#stage('xl/workbook.xml');
  }
  commit(): Promise<void> {
    // ExcelJS resolves to the writer, although its declarations say otherwise.
    return (this.#completion ??= adapt(this.#finish().then(() => this as unknown as void)));
  }
  async #finish() {
    try {
      this.#cancel.signal.throwIfAborted();
      const parts = await (this.#parts ??= this.#build());
      this.#publishRelationships();
      for (const name of [...parts.keys()]) this.#sendRemaining(parts, name);
      await this.#queue;
      await this.#package.finish();
      await Promise.all([this.#archive.finish(), this.#output.finish()]);
      this.#cancel.signal.throwIfAborted();
      this.#done = true;
    } catch (error) {
      this.abort(error);
      throw error;
    } finally {
      this.#cleanup();
    }
  }
}
