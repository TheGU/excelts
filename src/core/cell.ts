import { cellModel, decodeCell, type CellModel } from './cell-model.js';
import { copyNote, withCommentField, type Comment, type CellNote } from './note.js';
import { inheritedStyle } from './axis.js';
import { translateFormula } from './translate.js';
import type { DataValidation } from './validation.js';
import type { Worksheet } from './worksheet.js';
import {
  copyStyle,
  withStyleField,
  defaultStyle,
  type CellStyle,
  type Font,
  type Fill,
  type Alignment,
  type Borders,
  type Protection,
} from './style.js';
import { columnLabel } from './address.js';

import { ValueType, FormulaType } from './enums.js';
import {
  readValue,
  snapshotValue,
  displayText,
  valueType,
  type CellValue,
  type StoredCellValue,
  type FormulaResult,
} from './value.js';
export type { CellValue } from './value.js';

export type EditableStyle = { -readonly [K in keyof CellStyle]: CellStyle[K] };

// Only public access needs an editor. Whole replacements detach old views,
// while individual field writes validate a new snapshot before installing it.
class FieldEditor<T extends object> {
  readonly view = {} as { -readonly [K in keyof T]: T[K] };
  constructor(
    public snapshot: T,
    keys: readonly (keyof T)[],
    update: <K extends keyof T>(source: T, key: K, value: T[K]) => T,
  ) {
    for (const key of keys) {
      let present = snapshot[key] !== undefined;
      Object.defineProperty(this.view, key, {
        enumerable: present,
        configurable: !present,
        get: () => this.snapshot[key],
        set: (value: T[typeof key]) => {
          const next = update(this.snapshot, key, value);
          if (!present) {
            Object.defineProperty(this.view, key, { enumerable: true, configurable: false });
            present = true;
          }
          this.snapshot = next;
        },
      });
    }
    Object.preventExtensions(this.view);
  }
}

export class Cell {
  #value: StoredCellValue = null;
  #style: CellStyle | FieldEditor<CellStyle> = defaultStyle;
  // Single-cell areas reserve the address but do not link it to another cell.
  #anchor: Cell | 'single' | undefined;
  #shareStyle = true;
  #direct = false;
  #dependents = 0;
  #references = 0;

  #note: CellNote | FieldEditor<Comment> | undefined;
  #author = 'Author';
  /** @internal */
  get noteSnapshot(): CellNote | undefined {
    return this.#note instanceof FieldEditor ? this.#note.snapshot : this.#note;
  }
  get note(): CellNote | undefined {
    if (typeof this.#note !== 'object') return this.#note;
    if (!(this.#note instanceof FieldEditor)) {
      this.#note = new FieldEditor<Comment>(
        this.#note,
        ['texts', 'margins', 'protection', 'editAs'],
        withCommentField,
      );
    }
    return this.#note.view;
  }
  set note(value: CellNote | null | undefined) {
    this.#note = value == null ? undefined : copyNote(value);
    if (value == null) this.#author = 'Author';
  }
  /** @internal */
  get noteAuthor(): string {
    return this.#author;
  }
  /** @internal */
  attachNote(note: CellNote, author: string): void {
    this.note = note;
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
  set dataValidation(value: DataValidation | undefined) {
    if (value === undefined) this.worksheet.dataValidations.remove(this.address);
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
    return this.#direct || this.#dependents > 0 || this.#references > 0;
  }
  /** @internal */
  get directMerge(): 'shared' | 'independent' | undefined {
    return this.#direct ? (this.#shareStyle ? 'shared' : 'independent') : undefined;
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
      (this.#anchor && !this.#direct) ||
      this.worksheet.findCell(this.address) !== this ||
      this.worksheet.findCell(master.address) !== master
    )
      throw new Error('Invalid direct cell merge');
    if (this.#direct) this.release();
    this.#value = null;
    this.#direct = true;
    this.setAnchor(master, !ignoreStyle);
    master.#dependents++;
  }
  release(): void {
    if (!this.#direct) return;
    this.master.#dependents--;
    this.#direct = false;
    this.setAnchor(undefined);
  }
  unmerge(): void {
    if (this.#direct) this.release();
    else if (this.#anchor) this.worksheet.unMergeCells(this.address);
  }
  destroy(): void {
    if (this.#dependents || this.#references || (this.#anchor && !this.#direct))
      throw new Error('Unmerge cells before destroying this cell');
    const row = this.worksheet.findRow(this.row);
    if (row?.findCell(this.col) !== this) return;
    this.release();
    row.dropCell(this);
    this.#value = null;
    this.#note = undefined;
    this.#style = defaultStyle;
  }
  /** @internal */
  setAnchor(anchor: Cell | 'single' | undefined, shareStyle = true): void {
    if (!anchor && this.master !== this) {
      this.#style = copyStyle(
        inheritedStyle(
          this.worksheet.getRow(this.row).style,
          this.worksheet.existingColumn(this.col)?.style,
        ),
      );
    }
    this.#shareStyle = shareStyle;
    this.#anchor = anchor;
  }

  /** @internal */
  get used(): boolean {
    const { numFmt, font, fill, alignment, border, protection } = this.#ownStyle;
    return (
      this.#note !== undefined ||
      this.#value !== null ||
      Boolean(numFmt || font || fill || alignment || border || protection)
    );
  }

  get #styleOwner(): Cell {
    const shared = this.#direct ? this.#shareStyle : this.master.#shareStyle;
    return shared ? this.master : this;
  }
  get #ownStyle(): CellStyle {
    return this.#style instanceof FieldEditor ? this.#style.snapshot : this.#style;
  }
  /** @internal Read the stored style without allocating an editable object. */
  get styleSnapshot(): CellStyle {
    return this.#styleOwner.#ownStyle;
  }
  get style(): EditableStyle {
    const owner = this.#styleOwner;
    if (!(owner.#style instanceof FieldEditor))
      owner.#style = new FieldEditor<CellStyle>(
        owner.#style,
        ['font', 'numFmt', 'alignment', 'fill', 'border', 'protection'],
        withStyleField,
      );
    return owner.#style.view;
  }
  set style(style: CellStyle) {
    this.#styleOwner.#style = copyStyle(style);
  }
  #setStyle<K extends keyof CellStyle>(key: K, value: CellStyle[K]): void {
    const owner = this.#styleOwner;
    if (owner.#style instanceof FieldEditor) owner.#style.view[key] = value;
    else owner.#style = withStyleField(owner.#style, key, value);
  }
  get numFmt(): string | undefined {
    return this.styleSnapshot.numFmt;
  }
  set numFmt(numFmt: string | undefined) {
    this.#setStyle('numFmt', numFmt);
  }
  get font(): Font | undefined {
    return this.styleSnapshot.font;
  }
  set font(font: Font | undefined) {
    this.#setStyle('font', font);
  }
  get fill(): Fill | undefined {
    return this.styleSnapshot.fill;
  }
  set fill(fill: Fill | undefined) {
    this.#setStyle('fill', fill);
  }
  get border(): Borders | undefined {
    return this.styleSnapshot.border;
  }
  set border(value: Borders | undefined) {
    this.#setStyle('border', value);
  }
  get protection(): Protection | undefined {
    return this.styleSnapshot.protection;
  }
  set protection(value: Protection | undefined) {
    this.#setStyle('protection', value);
  }
  get alignment(): Alignment | undefined {
    return this.styleSnapshot.alignment;
  }
  set alignment(alignment: Alignment | undefined) {
    this.#setStyle('alignment', alignment);
  }

  readonly #sheet: Worksheet;
  get worksheet(): Worksheet {
    return this.#sheet;
  }
  constructor(
    worksheet: Worksheet,
    readonly row: number,
    readonly col: number,
  ) {
    this.#sheet = worksheet;
    Object.freeze(this);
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
    if (this.type !== ValueType.Formula) return undefined;
    const value = this.#value;
    return value && typeof value === 'object' && 'sharedFormula' in value
      ? FormulaType.Shared
      : FormulaType.Master;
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
    return displayText(this.master.#value);
  }
  toString(): string {
    return this.text;
  }
  toCsvString(): string {
    if (this.type === ValueType.Merge) return '';
    const value = this.#value;
    if (value instanceof Date) return value.toISOString();
    if (typeof value === 'boolean') return value ? '1' : '0';
    if (this.isHyperlink) return this.hyperlink!;
    if (typeof value === 'string' || this.type === ValueType.RichText)
      return '"' + this.text.replaceAll('"', '""') + '"';
    return this.text;
  }

  get formula(): string | undefined {
    const value = this.master.#value;
    if (!value || typeof value !== 'object') return undefined;
    if ('sharedFormula' in value) {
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
    const value = this.value;
    return value && typeof value === 'object' && 'result' in value ? value.result : undefined;
  }

  get hyperlink(): string | undefined {
    const value = this.master.#value;
    return value && typeof value === 'object' && 'hyperlink' in value ? value.hyperlink : undefined;
  }

  get model(): CellModel {
    return cellModel(this);
  }
  set model(model: CellModel) {
    if (this.master !== this || model.type === ValueType.Merge)
      throw new Error('Use worksheet methods for merged cells');
    const next = decodeCell(model);
    this.#value = next.value;
    this.#style = next.style;
    this.#note = next.note;
    this.#author = next.author;
  }

  get value(): StoredCellValue {
    return readValue(this.master.#value);
  }

  set value(value: CellValue) {
    this.master.#value = snapshotValue(value);
  }
}
