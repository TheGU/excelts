import { isDate } from './date.js';
import {
  StyleEditor,
  StyleLink,
  type StyleChange,
  type StyleValidation,
  type EditableFont,
  type EditableStyle,
} from './field-editor.js';
import {
  cellModel,
  decodeCell,
  modelAddress,
  type CellModel,
  type CellModelInput,
  type RestoreContext,
} from './cell-model.js';
import { copyNote, type NoteAssignment, type NoteInput, type CellNote } from './note.js';
import { inheritedStyle, type Axis } from './axis.js';
import { translateFormula } from './translate.js';
import type { FormulaEdits, GroupedFormula } from './formula-groups.js';
import type { DataValidation, DataValidationInput } from './validation.js';
import type { WorkbookBase } from '../workbook.js';
import type { Worksheet } from './worksheet.js';
import {
  withStyleField,
  hasStyle,
  defaultStyle,
  type CellStyle,
  type StylePatch,
  type ConditionalStyle,
  ownerStyle,
  type Fill,
  type Alignment,
  type Borders,
  type Protection,
} from './style.js';
import { columnLabel } from './address.js';
import { Range } from './range.js';

import { ValueType, FormulaType } from './enums.js';
import {
  assignCellValue,
  checkCellImage,
  captureCellValue,
  liveCellValue,
  isFormulaFollower,
  isFormulaMaster,
  type LiveCellValue,
  captureModelValue,
  type ModelValues,
  displayText,
  JsonValue,
  valueType,
  type CellValue,
  type StoredCellValue,
  type FormulaResult,
} from './value.js';
export type { CellValue } from './value.js';

/** What a sort moves to another address, with the live objects of the caller. */
export interface CellContent {
  readonly value: StoredCellValue;
  readonly style: CellStyle | StyleEditor | StyleLink;
  readonly note: CellNote | undefined;
  readonly author: string;
}

export class Cell<Owner extends WorkbookBase = WorkbookBase> {
  static readonly Types = ValueType;
  // Optional, so that an object literal still fits Partial<Cell>.
  declare readonly ['constructor']: Function & Partial<Pick<typeof Cell, 'Types'>>;

  #value: StoredCellValue = null;
  #style: CellStyle | StyleEditor | StyleLink = defaultStyle;
  // Single-cell areas reserve the address but do not link it to another cell.
  #anchor: Cell | 'single' | undefined;
  #mergeStyle: StyleLink | undefined;
  // A splice leaves the former cells detached, whether they moved or not.
  #state: 'direct' | 'moved' | 'removed' | undefined;
  #dependents = 0;
  #references = 0;

  #note: CellNote | undefined;
  #author = 'Author';
  /** @internal */
  get noteSnapshot(): NoteInput | undefined {
    return typeof this.#note === 'object' ? copyNote(this.#note) : this.#note;
  }
  get note(): CellNote | undefined {
    return this.#note;
  }
  set note(value: NoteAssignment | null | undefined) {
    if (this.#state) this.#checkAttached();
    if (value == null) {
      this.#note = undefined;
      this.#author = 'Author';
      return;
    }
    this.#note = copyNote(value, 'live') as CellNote;
  }
  /** @internal */
  get noteAuthor(): string {
    return this.#author;
  }
  /** @internal */
  attachNote(note: NoteInput, author: string): void {
    this.#note = structuredClone(copyNote(note)) as CellNote;
    this.#author = author;
  }

  get names(): string[] {
    return this.workbook.definedNames.getNamesEx(this);
  }
  set names(names: readonly string[]) {
    this.workbook.definedNames.replace(this, names);
  }
  get name(): string | undefined {
    return this.names[0];
  }
  set name(value: string | undefined) {
    this.names = value === undefined ? [] : [value];
  }
  addName(name: string): void {
    this.workbook.definedNames.addEx(this, name);
  }
  removeName(name: string): void {
    this.workbook.definedNames.removeEx(this, name);
  }
  removeAllNames(): void {
    this.workbook.definedNames.removeAllNames(this);
  }

  get dataValidation(): DataValidation | undefined {
    return this.worksheet.dataValidations.find(this.address);
  }
  set dataValidation(value: DataValidationInput | undefined) {
    if (value === undefined || value === null) this.worksheet.dataValidations.remove(this.address);
    else this.worksheet.dataValidations.add(this.address, value);
  }
  get master(): Cell {
    return this.#anchor === 'single' ? this : (this.#anchor ?? this);
  }
  get isMerged(): boolean {
    return (this.#anchor !== undefined && this.#anchor !== 'single') || this.hasMergeLinks;
  }
  /** @internal Individual cell links and manual references outside rectangular merges. */
  get hasMergeLinks(): boolean {
    return this.#state === 'direct' || this.#dependents > 0 || this.#references > 0;
  }
  /** @internal Manual counts have no known endpoint to validate during duplication. */
  get hasManualMergeRefs(): boolean {
    return this.#references > 0;
  }
  /** @internal */
  get directMerge(): 'shared' | 'independent' | undefined {
    if (this.#state !== 'direct') return undefined;
    const identity = this.styleIdentity;
    return identity && identity === this.master.styleIdentity ? 'shared' : 'independent';
  }

  addMergeRef(): void {
    this.#references++;
  }
  releaseMergeRef(): void {
    if (this.#references) this.#references--;
  }

  merge(master: Cell, ignoreStyle = false): void {
    if (
      master === this ||
      master.worksheet !== this.worksheet ||
      this.#dependents ||
      this.#references ||
      master.#anchor ||
      (this.#anchor && this.#state !== 'direct') ||
      this.worksheet.findCell(this.address) !== this ||
      this.worksheet.findCell(master.address) !== master
    )
      throw new Error('Invalid direct cell merge');
    if (this.#state === 'direct') this.release();
    this.#value = null;
    this.#state = 'direct';
    this.setAnchor(master, !ignoreStyle);
    if (ignoreStyle) Cell.linkStyles([master, this]);
    master.#dependents++;
  }
  release(): void {
    if (this.#state !== 'direct') return;
    this.master.#dependents--;
    this.#state = undefined;
    this.setAnchor(undefined);
  }
  unmerge(): void {
    if (this.#state === 'direct') this.release();
    else if (this.#anchor) {
      this.#checkAttached();
      this.worksheet.unMergeCells(this.address);
    }
  }
  destroy(): void {
    if (this.#dependents || this.#references || (this.#anchor && this.#state !== 'direct'))
      throw new Error('Unmerge cells before destroying this cell');
    const row = this.worksheet.findRow(this.row);
    if (row?.findCell(this.col) !== this) return;
    this.release();
    row.dropCell(this);
    this.#value = null;
    this.#note = undefined;
    this.#attach(defaultStyle);
  }
  /** @internal */
  inheritStyle(row: Axis, column: Axis | undefined) {
    this.#attach(inheritedStyle(row, column));
  }
  /** @internal */
  setAnchor(anchor: Cell | 'single' | undefined, shareStyle = true): void {
    if (!anchor && this.master !== this) {
      this.inheritStyle(this.worksheet.getRow(this.row), this.worksheet.existingColumn(this.col));
    }
    // Capture the style once at merge time. A later whole-style replacement
    // detaches only that cell, including when a follower is first read later.
    this.#mergeStyle = anchor === this && shareStyle ? this.#link() : undefined;
    if (anchor instanceof Cell && anchor !== this) {
      // A follower reads its master's value. Unmerging must not restore its own.
      this.#value = null;
      const shared = !shareStyle
        ? undefined
        : this.#state === 'direct'
          ? anchor.#link()
          : anchor.#mergeStyle;
      if (shared) this.#attach(shared);
    }
    this.#anchor = anchor;
  }
  /** @internal Setters reach the cells of a merge that had one style before it. */
  static linkStyles(cells: Iterable<Cell>): void {
    const first = new Map<StyleEditor, Cell>();
    for (const cell of cells) {
      const style = cell.#held;
      if (!(style instanceof StyleEditor)) continue;
      const other = first.get(style);
      if (other) cell.#attach(other.#link());
      else first.set(style, cell);
    }
  }
  #link(): StyleLink {
    if (!(this.#style instanceof StyleLink)) this.#attach(new StyleLink(this.#editor()));
    return this.#style as StyleLink;
  }

  /** @internal Stage a move without materializing a style view or copying a follower value. */
  relocated(row: number, col: number, styles: StyleValidation, formulas: FormulaEdits): Cell {
    const cell = new Cell(this.worksheet, row, col);
    const value = this.#value;
    // A follower has no value of its own. Check live objects again.
    if (value && typeof value === 'object') {
      const live = this.value;
      cell.#value = assignCellValue(
        this.storedFormula ? formulas.value(this, live as GroupedFormula, row, col) : live,
        true,
      );
    } else cell.#value = value;
    if (this.#note !== undefined) {
      void this.noteSnapshot;
      cell.#note = this.#note;
      cell.#author = this.#author;
    }
    styles.check(this.#held);
    // The new cell takes the place of this one among the holders of the style.
    cell.#style = this.#style;
    return cell;
  }

  /** @internal */
  get content(): CellContent {
    return { value: this.#value, style: this.#style, note: this.#note, author: this.#author };
  }
  /** @internal The cell stays at its address. A sort gives every content to exactly
   * one cell, so each style keeps its number of holders without counting again. */
  set content({ value, style, note, author }: CellContent) {
    this.#value = value;
    this.#style = style;
    this.#note = note;
    this.#author = author;
  }
  /** @internal The content of a new cell, for an address that a sort empties. */
  static blankContent(row: Axis, column: Axis | undefined): CellContent {
    const style = inheritedStyle(row, column);
    if (style instanceof StyleEditor) style.hold();
    return { value: null, style, note: undefined, author: 'Author' };
  }

  /** @internal The cell has left its position. Reads keep its former content.
   * A write would be lost, except through a style shared with the moved cell. */
  detach(moved: boolean): void {
    const style = this.#style;
    if (moved && style instanceof StyleEditor) style.displace();
    this.#state = moved && this.#held instanceof StyleEditor ? 'moved' : 'removed';
  }
  get #detached(): boolean {
    return this.#state === 'moved' || this.#state === 'removed';
  }
  #checkAttached(): void {
    if (!this.#detached) return;
    throw new Error(
      `Detached cell: a splice changed ${this.address}. Get the cell from the worksheet again`,
    );
  }

  /** @internal Take the place of a follower, which can only have a note of its own. */
  keepNote(follower: Cell): void {
    if (this.#note !== undefined) return;
    this.#note = follower.#note;
    this.#author = follower.#author;
  }

  /** @internal Reconnect a moved rectangle without changing its style sharing. */
  relocateMerge(source: Cell, master: Cell): void {
    this.#anchor = source.#anchor === 'single' ? 'single' : master;
    this.#mergeStyle = source.#mergeStyle;
  }

  /** @internal */
  get used(): boolean {
    const style = this.styleSnapshot;
    return this.#note !== undefined || this.#value !== null || hasStyle(style);
  }

  get #held(): CellStyle | StyleEditor {
    const style = this.#style;
    return style instanceof StyleLink ? style.editor : style;
  }
  #attach(style: CellStyle | StyleEditor | StyleLink): void {
    if (style instanceof StyleEditor) style.hold();
    if (this.#style instanceof StyleEditor) this.#style.release();
    this.#style = style;
  }
  #editor(): StyleEditor {
    const style = this.#held;
    if (style instanceof StyleEditor) return style;
    const editor = new StyleEditor(style);
    this.#attach(editor);
    return editor;
  }
  /** @internal Only live editors can share subsequent edits. */
  get styleIdentity(): object | undefined {
    const style = this.#held;
    return style instanceof StyleEditor ? style.identity : undefined;
  }
  /** @internal The original merge editor can outlive a replacement on the master. */
  get mergeStyleEditor(): StyleEditor | undefined {
    return this.#mergeStyle?.editor;
  }
  /** @internal */
  get mergeStyleLink(): StyleLink | undefined {
    return this.#mergeStyle;
  }
  /** @internal Restore only future followers. Existing cells carry their own model styles. */
  attachMergeStyle(editor: StyleEditor): void {
    if (this.#anchor !== this) throw new RangeError('Missing shared merge master');
    this.#mergeStyle = this.#held === editor ? this.#link() : new StyleLink(editor);
  }
  /** @internal A restored follower belongs to the style of its merge if they are the same. */
  joinMergeStyle(): void {
    const shared = this.master.#mergeStyle;
    if (shared && this.#held === shared.editor) this.#attach(shared);
  }
  /** @internal The snapshot or the editor that the cell shares. */
  get heldStyle(): CellStyle | StyleEditor {
    return this.#held;
  }
  /** @internal Read the stored style without allocating an editable object. */
  get styleSnapshot(): CellStyle {
    const style = this.#held;
    return style instanceof StyleEditor ? style.snapshot : style;
  }
  get style(): EditableStyle {
    const style = this.#held;
    // A new editable view of a detached cell would not reach the worksheet.
    if (this.#detached && !(style instanceof StyleEditor)) return style as EditableStyle;
    return this.#editor().view;
  }
  set style(style: ConditionalStyle) {
    if (this.#state) this.#checkAttached();
    this.#attach(StyleEditor.assign(ownerStyle(style)));
  }
  /** @internal Share the editable handle without allocating its public view. */
  get styleEditor(): StyleEditor {
    return this.#editor();
  }
  /** @internal Reuse a format from a document load or row duplication. */
  attachStyle(editor: StyleEditor) {
    this.#attach(editor);
  }
  // Leave a style that others use, unless they are cells of the same merge.
  #change(edit: (editor: StyleEditor) => void): void {
    const held = this.#style;
    const editor = this.#editor();
    if (editor.holders <= 1) return edit(editor);
    const link = held instanceof StyleLink ? held : undefined;
    // The former handle of a moved cell can no longer give it a new style.
    if (!link) this.#checkAttached();
    const own = editor.fork();
    edit(own);
    if (link) link.editor = own;
    else this.#attach(own);
  }
  #setStyle<K extends keyof CellStyle>(key: K, value: CellStyle[K]): void {
    if (this.#state !== 'moved') this.#checkAttached();
    const style = this.#held;
    if (key === 'numFmt' && !(style instanceof StyleEditor))
      this.#style = withStyleField(style, key, value);
    else this.#change((editor) => editor.set(key, value));
  }
  /** @internal */
  patchStyle(patch: StylePatch): void {
    this.#change((editor) => editor.patch(patch));
  }
  /** @internal Announce this cell to a row or column setter, then change it. */
  coverStyle(change: StyleChange<keyof CellStyle>): void {
    change.cover(this.#style);
  }
  /** @internal */
  changeStyle(change: StyleChange<keyof CellStyle>): void {
    const style = this.#style;
    if (style instanceof StyleLink) change.link(style);
    else this.#attach(change.style(style));
  }
  get numFmt(): string | undefined {
    const style = this.#held;
    return style instanceof StyleEditor ? style.read('numFmt') : style.numFmt;
  }
  set numFmt(numFmt: string | undefined) {
    this.#setStyle('numFmt', numFmt);
  }
  #field<K extends keyof CellStyle>(key: K): EditableStyle[K] {
    const style = this.#held;
    if (style instanceof StyleEditor) return style.read(key);
    if (style[key] === undefined) return undefined;
    if (this.#detached) return style[key] as EditableStyle[K];
    return this.#editor().read(key);
  }
  get font(): EditableFont | undefined {
    return this.#field('font');
  }
  set font(font: EditableFont | undefined) {
    this.#setStyle('font', font);
  }
  get fill(): EditableStyle['fill'] {
    return this.#field('fill');
  }
  set fill(fill: Fill | undefined) {
    this.#setStyle('fill', fill);
  }
  get border(): EditableStyle['border'] {
    return this.#field('border');
  }
  set border(value: Borders | undefined) {
    this.#setStyle('border', value);
  }
  get protection(): EditableStyle['protection'] {
    return this.#field('protection');
  }
  set protection(value: Protection | undefined) {
    this.#setStyle('protection', value);
  }
  get alignment(): EditableStyle['alignment'] {
    return this.#field('alignment');
  }
  set alignment(alignment: Alignment | undefined) {
    this.#setStyle('alignment', alignment);
  }

  readonly #sheet: Worksheet<Owner>;
  get worksheet(): Worksheet<Owner> {
    return this.#sheet;
  }
  // The position is read-only, as in ExcelJS. The handle stays open to custom fields.
  readonly #row: number;
  readonly #col: number;
  get row(): number {
    return this.#row;
  }
  get col(): number {
    return this.#col;
  }
  constructor(worksheet: Worksheet<Owner>, row: number, col: number) {
    this.#sheet = worksheet;
    this.#row = row;
    this.#col = col;
  }

  get workbook() {
    return this.worksheet.workbook;
  }
  // ExcelJS Address allows a temporary label. Ownership always follows the worksheet.
  #sheetName: string | undefined;
  get sheetName(): string | undefined {
    return this.#sheetName;
  }
  set sheetName(value: string | undefined) {
    this.#sheetName = value;
  }
  get fullAddress() {
    return { sheetName: this.worksheet.name, address: this.address, row: this.row, col: this.col };
  }

  get address(): string {
    return columnLabel(this.col) + this.row;
  }

  get $col$row(): string {
    return '$' + columnLabel(this.col) + '$' + this.row;
  }
  isMergedTo(master: Cell): boolean {
    return this !== master && this.#anchor === master;
  }
  get type(): ValueType {
    return this.master === this ? valueType(this.#value) : ValueType.Merge;
  }
  get effectiveType(): ValueType {
    if (this.master !== this) return this.master.effectiveType;
    return this.type === ValueType.Formula ? valueType(this.result ?? null) : this.type;
  }
  get formulaType(): FormulaType | undefined {
    // A linked formula has the hyperlink type.
    const value = this.#value;
    if (!value || typeof value !== 'object') return undefined;
    if (isFormulaFollower(value)) return FormulaType.Shared;
    return isFormulaMaster(value) ? FormulaType.Master : undefined;
  }
  get isHyperlink(): boolean {
    return this.type === ValueType.Hyperlink;
  }
  get html(): string {
    return this.text
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;')
      .replaceAll('"', '&quot;')
      .replaceAll("'", '&apos;');
  }
  get text(): string {
    const stored = this.master.#value;
    return displayText(stored instanceof JsonValue ? stored : this.value);
  }
  toString(): string {
    return this.text;
  }
  toCsvString(): string {
    if (this.type === ValueType.Merge) return '';
    const value = this.#value;
    if (isDate(value)) return Date.prototype.toISOString.call(value);
    if (typeof value === 'boolean') return value ? '1' : '0';
    if (this.isHyperlink) return this.hyperlink!;
    if (typeof value === 'string' || this.type === ValueType.RichText)
      return '"' + this.text.replaceAll('"', '""') + '"';
    return this.text;
  }

  get formula(): string | undefined {
    const value = this.master.#value;
    if (!value || typeof value !== 'object') return undefined;
    if (isFormulaFollower(value)) {
      const origin = this.worksheet.formulaSource(value.sharedFormula);
      if (!origin) return undefined;
      return translateFormula(
        origin.formula,
        this.master.row - origin.row,
        this.master.col - origin.col,
      );
    }
    return 'formula' in value ? value.formula : undefined;
  }

  get result(): FormulaResult | undefined {
    const stored = this.master.#value;
    if (stored instanceof JsonValue) return undefined;
    const value = liveCellValue(stored);
    return value && typeof value === 'object' && 'result' in value ? value.result : undefined;
  }

  get hyperlink(): string | undefined {
    const value = this.master.#value;
    return value && typeof value === 'object' && 'hyperlink' in value ? value.hyperlink : undefined;
  }

  get model(): CellModel {
    return cellModel(this);
  }
  set model(model: CellModelInput) {
    this.applyModel(model, modelAddress(model.address));
  }
  /** @internal Keep value and style links local to the enclosing assignment. */
  applyModel(
    model: Omit<CellModelInput, 'address'>,
    address: ReturnType<typeof modelAddress>,
    context?: RestoreContext,
  ): void {
    if (this.master !== this || model.type === ValueType.Merge)
      throw new Error('Use worksheet methods for merged cells');
    this.#checkAttached();
    const next = decodeCell(model, this, address, context);
    this.#value = next.value;
    this.#attach(next.style);
    this.#note = next.note;
    this.#author = next.author;
  }

  /** @internal Copy live values without opening imported strings or errors. */
  captureValue(context: ModelValues) {
    return captureModelValue(this.#value, context);
  }

  /** @internal Validate and capture live records before serializing a model or row. */
  get valueSnapshot(): StoredCellValue {
    return captureCellValue(this.master.#value);
  }
  /** @internal The formula record without a copy, with or without a group. */
  get storedFormula(): GroupedFormula | undefined {
    const value = this.#value;
    if (!value || typeof value !== 'object') return undefined;
    return isFormulaFollower(value) || isFormulaMaster(value) ? value : undefined;
  }
  /** @internal Check a value now and install it once the whole edit is valid.
   * The undo leaves a value alone that has been assigned since. */
  prepareValue(value: CellValue): () => () => void {
    void this.valueSnapshot;
    const next = checkCellImage(assignCellValue(value, true), this.worksheet.workbook);
    return () => {
      const previous = this.#value;
      this.#value = next;
      return () => {
        if (this.#value === next) this.#value = previous;
      };
    };
  }
  /** @internal The range already covers valid rows. Keep the live cached result. */
  extendSharedRange(bottom: number, right = 0): void {
    const value = this.storedFormula;
    if (!value || !('ref' in value) || !value.ref) return;
    const range = Range.parse(value.ref);
    if (range.bottom >= bottom && range.right >= right) return;
    const { range: ref } = new Range(
      range.top,
      range.left,
      Math.max(range.bottom, bottom),
      Math.max(range.right, right),
    );
    this.#value = Object.freeze({ ...value, ref });
  }
  /** @internal A value from a file keeps what Excel would not accept as input. */
  loadValue(value: CellValue): void {
    this.master.#value = assignCellValue(value, true);
  }
  /** @internal A public read and re-assignment would detach live rich text
   * and error objects. Return a way to restore the exact previous value. */
  writeFillValue(value: CellValue): () => void {
    const target = this.master;
    const previous = target.#value;
    target.value = value;
    return () => {
      target.#value = previous;
    };
  }
  get value(): LiveCellValue {
    const stored = this.master.#value;
    // Only the public wrapper omits null. Preserve the stored result for model transfers.
    if (stored && typeof stored === 'object' && 'result' in stored && stored.result === null) {
      const { result: _result, ...formula } = stored;
      return formula;
    }
    return liveCellValue(stored);
  }

  set value(value: CellValue) {
    const target = this.master;
    if (target.#state) target.#checkAttached();
    target.#value = checkCellImage(assignCellValue(value), target.worksheet.workbook);
  }
}
