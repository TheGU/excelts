import type { Cell, EditableStyle } from './cell.js';
import {
  copyStyle,
  defaultStyle,
  type CellStyle,
  type Font,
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
  #style = defaultStyle;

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
  get style(): CellStyle {
    return this.#style;
  }
  set style(style: CellStyle) {
    this.#style = copyStyle(style);
  }

  protected abstract visitExisting(visit: (cell: Cell) => void): void;
  #apply<K extends keyof CellStyle>(key: K, value: CellStyle[K]): void {
    this.style = { ...this.style, [key]: value };
    this.visitExisting((cell) => {
      const fields: EditableStyle = cell;
      fields[key] = this.style[key];
    });
  }
  get numFmt() {
    return this.style.numFmt;
  }
  set numFmt(value: string | undefined) {
    this.#apply('numFmt', value);
  }
  get font() {
    return this.style.font;
  }
  set font(value: Font | undefined) {
    this.#apply('font', value);
  }
  get fill() {
    return this.style.fill;
  }
  set fill(value: Fill | undefined) {
    this.#apply('fill', value);
  }
  get border(): Borders | undefined {
    return this.style.border;
  }
  set border(value: Borders | undefined) {
    this.#apply('border', value);
  }
  get protection(): Protection | undefined {
    return this.style.protection;
  }
  set protection(value: Protection | undefined) {
    this.#apply('protection', value);
  }
  get alignment() {
    return this.style.alignment;
  }
  set alignment(value: Alignment | undefined) {
    this.#apply('alignment', value);
  }
}

export function inheritedStyle(row: CellStyle, column: CellStyle = defaultStyle): CellStyle {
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
