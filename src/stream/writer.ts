import { looseFlag } from '../core/loose.js';
/// <reference lib="esnext.disposable" preserve="true" />
import { dateTime } from '../core/date.js';
import { WorksheetWriter, type CommittedGroup, type SheetProgress } from './worksheet-stream.js';
import { adapt } from '../promise.js';
import { createOutput, createSpool } from '#file';
import { StreamingWorkbook, Workbook, type AddWorksheetOptions } from '../workbook.js';
import type { WorkbookModel, WorkbookModelInput } from '../workbook-model.js';
import type { ByteSink } from '../platform/streams.js';
import type { Image, ImagePart } from '../core/image.js';
import { isFormulaFollower, isFormulaMaster, type CellFormulaValue } from '../core/value.js';
import type { Cell } from '../core/cell.js';
import type { Row } from '../core/row.js';
import type { Color } from '../core/style.js';
import type { Worksheet } from '../core/worksheet.js';
import { Range as Dimensions } from '../core/dimensions.js';
import { Range } from '../core/range.js';
import { streamLabels } from '../xlsx/metadata.js';
import { protectionXml } from '../xlsx/protection.js';
import { Styles } from '../xlsx/styles.js';
import { checkImplicitStyleLimit, defaultImplicitStyleLimit } from '../xlsx/write-options.js';
import { invalid } from '../xlsx/reader/budget.js';
import { SharedStrings } from '../xlsx/shared-strings.js';
import {
  captureSheetSettings,
  columnsXml,
  projectedRows,
  rowXml,
  worksheetPreamble,
} from '../xlsx/worksheet.js';
import { readOnlyView } from '../core/collection-view.js';
import { officeTheme } from '../xlsx/office-theme.js';
import { commentReference, startPackage, packageParts, type StagedRows } from '../xlsx/write.js';
import { WorkbookArchive } from './writer-archive.js';
import { streamZip, zipOptions, type ArchiverZipOptions, type Part } from './zip.js';

export interface WorkbookWriterOptions {
  stream?: ByteSink;
  filename?: string;
  useStyles?: boolean;
  /** Workbook-wide budget for generated cell styles, across all commits. */
  maxImplicitStyleCells?: number;
  useSharedStrings?: boolean;
}
export interface WorkbookStreamWriterOptions extends WorkbookWriterOptions {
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
  readonly #extent = new Dimensions();
  readonly #progress: SheetProgress = { startedData: false, hasComments: false, committed: false };
  #closed = false;
  end = '';
  columnsXml = '';
  readonly #initialFit: boolean;
  readonly #observer: ReturnType<WorksheetWriter['stream']['bindRows']>;
  relationshipId?: string;
  #fragment: { row: Row; stringCount: number } | undefined;
  #captured?: StagedRows['captured'];
  #protecting: ReturnType<Worksheet['holdProtection']>;
  // A password requested before the commit can still be hashing.
  async settleProtection(): Promise<void> {
    const protection = await this.#protecting;
    if (protection !== undefined) this.captured.protectionXml = protectionXml(protection);
  }
  get captured() {
    if (!this.#captured) throw new Error('Worksheet has not been committed');
    return this.#captured;
  }
  publishRelationship() {
    if (this.relationshipId !== undefined) this.#progress.rId = this.relationshipId;
  }
  get dimension() {
    return this.#extent.range;
  }
  constructor(
    readonly sheet: WorksheetWriter,
    private readonly strings: SharedStrings,
    styles: Styles,
    private readonly registerComments: () => void,
  ) {
    this.#initialFit = sheet.pageSetup.fitToPage ?? false;
    sheet.bindWriter(this.#groups, this.#progress);
    this.#observer = sheet.stream.bindRows(
      styles.registeredModels,
      () => (this.#progress.startedData ? this.spool.size : undefined),
      (row) => {
        // Validate against the registry as it stood when the fragment closed,
        // before flushing any older pending rows can add strings.
        this.#fragment = { row, stringCount: strings.count };
        try {
          row.commit();
        } finally {
          this.#fragment = undefined;
        }
      },
    );
    this.#observer.append(worksheetPreamble(sheet, this.#initialFit));
    this.context = {
      strings: undefined,
      styles,
      links: [],
      relationships: [],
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
      if (!this.#progress.startedData)
        this.columnsXml = columnsXml(
          sheet,
          this.context.styles,
          sheet.propertiesForExport.defaultColWidth,
        );
      const fragment = this.#fragment?.row === row ? this.#fragment : undefined;
      for (const cell of row?.allocatedCells() ?? []) {
        if (cell.used) this.#extent.expand(number, cell.col, number, cell.col);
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
        }
      }
      // A commit may also flush ordinary rows. Only this validated fragment
      // may refer to the output registry by index.
      const context = fragment
        ? { ...this.context, registeredStringCount: fragment.stringCount }
        : this.context;
      const xml = rowXml(item, context, this.#groups);
      this.spool.append(xml);
      // Fragment writes expose their original bytes, including partial tokens.
      // Only generated rows need mirroring here.
      if (!fragment) {
        if (!this.#progress.startedData) this.#observer.append(this.columnsXml + '<sheetData>');
        this.#observer.append(xml);
      }
      this.#progress.startedData = true;
      if (!this.#progress.hasComments && this.notes.length) {
        this.#progress.hasComments = true;
        this.registerComments();
      }
      sheet.releaseThrough(number);
    }
    if (!through) {
      for (const region of sheet.mergedRanges)
        this.#extent.expand(region.top, region.left, region.bottom, region.right);
      this.#groups.clear();
      this.#captured = captureSheetSettings(sheet, this.context, this.#initialFit);
      this.#protecting = sheet.holdProtection();
      sheet.closeRows();
      this.#closed = true;
      this.#progress.committed = true;
      this.sheet.stream.close(true);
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
  part(name: string, bytes: Uint8Array) {
    return this.#observer.pipes.observe(
      { name, bytes, body: this.spool.read(), end: this.end },
      this.columnsXml,
    );
  }
  dispose(error?: Error) {
    this.#observer.pipes.dispose(error);
    this.#groups.clear();
    this.#closed = true;
    this.sheet.stream.close(false);
    this.sheet.closeRows();
    this.spool.dispose();
  }
}

export class WorkbookWriter extends StreamingWorkbook {
  readonly #output: ReturnType<typeof createOutput>;
  readonly #styles: Styles;
  readonly #strings = new SharedStrings();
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
    if (typeof value !== 'boolean') throw new TypeError('Invalid workbook useSharedStrings option');
    this.#useSharedStrings = value;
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
  #parts: Promise<Map<string, Part>> | undefined;
  readonly #media: ImagePart[] = [];
  #pendingMedia: Promise<void> = Promise.resolve();
  #done = false;
  #started = false;
  readonly #abort = () => this.abort(this.#signal?.reason);
  constructor(options: WorkbookStreamWriterOptions = {}) {
    super();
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
    if (typeof useStyles !== 'boolean' || typeof useSharedStrings !== 'boolean')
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
      filename = options.filename;
      signal?.throwIfAborted();
      if (filename === '') filename = undefined;
    }
    this.#styles = new Styles(useStyles, maxImplicitStyleCells);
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
        if (typeof useSharedStrings !== 'boolean')
          throw new TypeError('Invalid worksheet useSharedStrings option');
        shared = useSharedStrings;
      }
      if ('tabColor' in options && options.tabColor !== undefined)
        options = { ...options, properties: { tabColor: options.tabColor, ...options.properties } };
    }
    const sheet = this.addSheet(WorksheetWriter<this>, name, options);
    sheet.useSharedStrings = shared;
    const rows = new SheetRows(sheet, this.#strings, this.#styles, () => {
      this.#commentRefs.push(commentReference(sheet.id));
    });
    this.#sheets.set(sheet.id, rows);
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
  override removeWorksheetEx(sheet: Worksheet): void {
    if (this.#started) throw new Error('Workbook already finalized');
    const rows = this.#sheets.get(sheet.id);
    if (rows?.sheet === sheet) {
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
      await this.#startup.ready;
      for (const rows of this.#sheets.values()) await rows.settleProtection();
      await this.#stageMedia();
      this.#cancel.signal.throwIfAborted();
      const files = packageParts(
        this,
        this.#media,
        this.#styles,
        this.#strings.count ? this.#strings : undefined,
        this.themeForExport ?? this.#defaultTheme,
        this.#sheets,
        this.#startup,
      );
      const parts = new Map<string, Part>();
      for (const [name, bytes] of Object.entries(files)) {
        const match = /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(name);
        const rows = match && this.#sheets.get(Number(match[1]));
        parts.set(name, rows ? rows.part(name, bytes) : { name, bytes });
      }
      return parts;
    } catch (error) {
      this.abort(error);
      throw error;
    }
  }
  // Supplemental part methods seal the worksheet set and stage the named part
  // once. The final commit writes all remaining parts and the ZIP directory.
  readonly #first = new Set<string>();
  #stage(name: string) {
    return adapt(this.#prepare(name));
  }
  async #prepare(name: string) {
    if (this.#completion) throw new Error('Workbook already finalized');
    this.#cancel.signal.throwIfAborted();
    const parts = await (this.#parts ??= this.#build());
    if (name === 'xl/_rels/workbook.xml.rels') this.#publishRelationships();
    if (parts.has(name)) this.#first.add(name);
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
    return (this.#completion ??= adapt(this.#finish()));
  }
  async #finish() {
    try {
      this.#cancel.signal.throwIfAborted();
      const parts = await (this.#parts ??= this.#build());
      this.#publishRelationships();
      const order = new Set([...this.#first, ...parts.keys()]);
      await streamZip(
        [...order].map((name) => parts.get(name)!),
        this.#zip,
        (chunk) => {
          const copies = this.#archive.write(chunk);
          const primary = this.#output.write(chunk);
          return copies ? Promise.all([primary, copies]).then(() => {}) : primary;
        },
        this.#cancel.signal,
        this.#archive.part,
      );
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
