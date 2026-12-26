import { looseNumber } from './loose.js';
import type { Cell } from './cell.js';
import {
  StyleChange,
  StyleEditor,
  StyleLink,
  type StyleValidation,
  type EditableFont,
  type EditableStyle,
} from './field-editor.js';
import {
  copyStyle,
  formatDetails,
  defaultStyle,
  type CellStyle,
  type ConditionalStyle,
  ownerStyle,
  type Fill,
  type Alignment,
  type Borders,
  type Protection,
} from './style.js';

export function outline(level: number): number {
  if (!Number.isInteger(level) || level < 0 || level > 7)
    throw new RangeError('Outline level must be between 0 and 7');
  return level;
}

// Rows and columns establish defaults for new cells. A property setter
// additionally propagates that field to the cells selected by each axis.
export abstract class Axis {
  #hidden = false;
  #level = 0;
  #style: CellStyle | StyleEditor = defaultStyle;

  /** @internal Reject edits that no longer reach the worksheet. */
  protected checkAttached(): void {}

  get hidden(): boolean {
    return this.#hidden;
  }
  set hidden(input: boolean) {
    this.checkAttached();
    // As in ExcelJS, truthiness decides.
    this.#hidden = !!input;
  }
  get outlineLevel(): number {
    return this.#level;
  }
  set outlineLevel(input: number | undefined) {
    this.checkAttached();
    const value = looseNumber(input);
    this.#level = value === undefined ? 0 : outline(value);
  }
  /** @internal */
  get styleSnapshot(): CellStyle {
    return this.#style instanceof StyleEditor ? this.#style.snapshot : this.#style;
  }
  get style(): EditableStyle {
    return this.styleEditor.view;
  }
  set style(style: ConditionalStyle) {
    this.checkAttached();
    this.attachStyle(StyleEditor.assign(ownerStyle(style)));
  }
  /** @internal Only live editors can share subsequent edits. */
  get styleIdentity(): object | undefined {
    return this.#style instanceof StyleEditor ? this.#style.identity : undefined;
  }
  /** @internal Share the editable handle without allocating its public view. */
  get styleEditor(): StyleEditor {
    if (this.#style instanceof StyleEditor) return this.#style;
    const editor = new StyleEditor(this.#style);
    this.attachStyle(editor);
    return editor;
  }
  /** @internal Reuse a format from a document load or row duplication. */
  attachStyle(style: CellStyle | StyleEditor) {
    if (style instanceof StyleEditor) style.hold();
    if (this.#style instanceof StyleEditor) this.#style.release();
    this.#style = style;
  }
  /** @internal Take the style of a staged axis that is about to be dropped. */
  protected takeStyle(source: Axis): void {
    this.attachStyle(source.styleEditor);
    source.attachStyle(defaultStyle);
  }

  // The two methods below move a style without changing its number of holders.
  /** @internal Take over checked defaults without validating them again. */
  protected adoptDefaults(source: Axis): void {
    this.#hidden = source.#hidden;
    this.#level = source.#level;
    this.#style = source.#style;
  }

  /** @internal A moved axis retains its editable style, if one was allocated. */
  protected relocateStyle(source: Axis, styles: StyleValidation): void {
    this.#style = source.styleForMove(styles);
  }

  /** @internal Capture the handle before an overlapping move changes its owner. */
  protected styleForMove(styles: StyleValidation): CellStyle | StyleEditor {
    styles.check(this.#style);
    return this.#style;
  }

  /** Visit the cells of a setter, and the merges with followers that nobody has read. */
  protected abstract visitExisting(visit: (cell: Cell | StyleLink) => void): void;
  #apply<K extends keyof CellStyle>(key: K, value: CellStyle[K]): void {
    this.checkAttached();
    const change = new StyleChange(key, value);
    const clear = value === undefined;
    if (clear) void this.styleEditor;
    const cells: (Cell | StyleLink)[] = [];
    change.cover(this.#style);
    this.visitExisting((cell) => {
      cells.push(cell);
      if (cell instanceof StyleLink) change.cover(cell);
      else cell.coverStyle(change);
    });
    const style = this.#style;
    this.attachStyle(clear ? change.editor(style as StyleEditor, true) : change.style(style));
    for (const cell of cells) {
      if (cell instanceof StyleLink) change.link(cell);
      else cell.changeStyle(change);
    }
  }
  get numFmt() {
    const style = this.#style;
    return style instanceof StyleEditor ? style.read('numFmt') : style.numFmt;
  }
  set numFmt(value: string | undefined) {
    this.#apply('numFmt', value);
  }
  #field<K extends keyof CellStyle>(key: K): EditableStyle[K] {
    if (!(this.#style instanceof StyleEditor) && this.#style[key] === undefined) return undefined;
    return this.styleEditor.read(key);
  }
  get font(): EditableFont | undefined {
    return this.#field('font');
  }
  set font(value: EditableFont | undefined) {
    this.#apply('font', value);
  }
  get fill(): EditableStyle['fill'] {
    return this.#field('fill');
  }
  set fill(value: Fill | undefined) {
    this.#apply('fill', value);
  }
  get border(): EditableStyle['border'] {
    return this.#field('border');
  }
  set border(value: Borders | undefined) {
    this.#apply('border', value);
  }
  get protection(): EditableStyle['protection'] {
    return this.#field('protection');
  }
  set protection(value: Protection | undefined) {
    this.#apply('protection', value);
  }
  get alignment(): EditableStyle['alignment'] {
    return this.#field('alignment');
  }
  set alignment(value: Alignment | undefined) {
    this.#apply('alignment', value);
  }
}

export function inheritedStyle(row: Axis, column: Axis | undefined): CellStyle | StyleEditor {
  const rowStyle = row.styleSnapshot;
  const columnStyle = column?.styleSnapshot;
  const style = combineDefaults(rowStyle, columnStyle);
  if (!style.font && !style.border && !style.alignment && !style.fill && !style.protection)
    return style;
  // Mostly one of the two has a format. Share its components without reading them.
  if (column && style === columnStyle) return column.styleEditor.fork();
  if (style === rowStyle) return row.styleEditor.fork();
  return new StyleEditor(style, {
    font: row.font ?? column?.font,
    fill: row.fill ?? column?.fill,
    border: row.border ?? column?.border,
    alignment: row.alignment ?? column?.alignment,
    protection: row.protection ?? column?.protection,
  });
}
export function combineDefaults(row: CellStyle, column: CellStyle = defaultStyle): CellStyle {
  // An explicit clear stays on its owner. Only nonempty codes are inherited.
  if (row === defaultStyle && column.numFmt !== '') return column;
  if (column === defaultStyle && row.numFmt !== '') return row;
  const details = formatDetails(row);
  return copyStyle(
    {
      font: row.font ?? column.font,
      numFmt: details.numFmtId === undefined ? row.numFmt || column.numFmt || undefined : undefined,
      fill: row.fill ?? column.fill,
      border: row.border ?? column.border,
      protection: row.protection ?? column.protection,
      alignment: row.alignment ?? column.alignment,
    },
    {
      numFmtId: details.numFmtId ?? formatDetails(column).numFmtId,
      quotePrefix: details.quotePrefix ?? formatDetails(column).quotePrefix,
      cellStyle: details.cellStyle ?? formatDetails(column).cellStyle,
    },
  );
}
