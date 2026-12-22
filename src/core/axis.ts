import type { Cell } from './cell.js';
import { StyleEditor, type EditableFont, type EditableStyle } from './field-editor.js';
import {
  copyStyle,
  withStyleField,
  defaultStyle,
  type CellStyle,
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

// Rows and columns establish defaults for new cells. A later property edit also
// updates that one property on cells that have already been created.
export abstract class Axis {
  #hidden = false;
  #level = 0;
  #style: CellStyle | StyleEditor = defaultStyle;

  get hidden(): boolean {
    return this.#hidden;
  }
  set hidden(value: boolean) {
    if (typeof value !== 'boolean') throw new TypeError('Expected boolean visibility');
    this.#hidden = value;
  }
  get outlineLevel(): number {
    return this.#level;
  }
  set outlineLevel(value: number | undefined) {
    this.#level = value === undefined ? 0 : outline(value);
  }
  /** @internal */
  get styleSnapshot(): CellStyle {
    return this.#style instanceof StyleEditor ? this.#style.snapshot : this.#style;
  }
  get style(): EditableStyle {
    if (!(this.#style instanceof StyleEditor)) this.#style = new StyleEditor(this.#style);
    return this.#style.view;
  }
  set style(style: CellStyle) {
    this.#style = copyStyle(style);
  }

  protected abstract visitExisting(visit: (cell: Cell) => void): void;
  #apply<K extends keyof CellStyle>(key: K, value: CellStyle[K]): void {
    if (key === 'font' && !(this.#style instanceof StyleEditor))
      this.#style = new StyleEditor(this.#style);
    if (this.#style instanceof StyleEditor) this.#style.set(key, value);
    else this.#style = withStyleField(this.#style, key, value);
    const field = key === 'font' ? value : this.styleSnapshot[key];
    this.visitExisting((cell) => {
      const fields: EditableStyle = cell;
      fields[key] = field;
    });
  }
  get numFmt() {
    return this.styleSnapshot.numFmt;
  }
  set numFmt(value: string | undefined) {
    this.#apply('numFmt', value);
  }
  get font(): EditableFont | undefined {
    if (!(this.#style instanceof StyleEditor)) {
      if (!this.#style.font) return undefined;
      this.#style = new StyleEditor(this.#style);
    }
    return this.#style.readFont();
  }
  set font(value: EditableFont | undefined) {
    this.#apply('font', value);
  }
  get fill() {
    return this.styleSnapshot.fill;
  }
  set fill(value: Fill | undefined) {
    this.#apply('fill', value);
  }
  get border(): Borders | undefined {
    return this.styleSnapshot.border;
  }
  set border(value: Borders | undefined) {
    this.#apply('border', value);
  }
  get protection(): Protection | undefined {
    return this.styleSnapshot.protection;
  }
  set protection(value: Protection | undefined) {
    this.#apply('protection', value);
  }
  get alignment() {
    return this.styleSnapshot.alignment;
  }
  set alignment(value: Alignment | undefined) {
    this.#apply('alignment', value);
  }
}

export function inheritedStyle(row: Axis, column: Axis | undefined): CellStyle | StyleEditor {
  const style = copyStyle(combineDefaults(row.styleSnapshot, column?.styleSnapshot));
  return style.font ? new StyleEditor(style, row.font ?? column?.font) : style;
}
function combineDefaults(row: CellStyle, column: CellStyle = defaultStyle): CellStyle {
  if (row === defaultStyle) return column;
  if (column === defaultStyle) return row;
  return {
    font: row.font ?? column.font,
    numFmt: row.numFmt ?? column.numFmt,
    fill: row.fill ?? column.fill,
    border: row.border ?? column.border,
    protection: row.protection ?? column.protection,
    alignment: row.alignment ?? column.alignment,
  };
}
