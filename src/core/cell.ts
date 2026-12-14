import {
  copyStyle,
  defaultStyle,
  type CellStyle,
  type Font,
  type Fill,
  type Alignment,
} from './style.js';
import { columnLabel } from './address.js';

export type CellValue = string | number | boolean | Date | null;

export class Cell {
  #value: CellValue = null;
  #style = defaultStyle;
  #anchor: Cell | undefined;

  get master(): Cell {
    return this.#anchor ?? this;
  }
  get isMerged(): boolean {
    return this.#anchor !== undefined;
  }
  /** @internal */
  setAnchor(anchor: Cell | undefined): void {
    this.#anchor = anchor;
  }

  /** @internal */
  get used(): boolean {
    const { numFmt, font, fill, alignment } = this.#style;
    return this.#value !== null || Boolean(numFmt || font || fill || alignment);
  }

  get style(): CellStyle {
    return this.master.#style;
  }
  set style(style: CellStyle) {
    this.master.#style = copyStyle(style);
  }
  get numFmt(): string | undefined {
    return this.style.numFmt;
  }
  set numFmt(numFmt: string | undefined) {
    this.style = { ...this.style, numFmt };
  }
  get font(): Font | undefined {
    return this.style.font;
  }
  set font(font: Font | undefined) {
    this.style = { ...this.style, font };
  }
  get fill(): Fill | undefined {
    return this.style.fill;
  }
  set fill(fill: Fill | undefined) {
    this.style = { ...this.style, fill };
  }
  get alignment(): Alignment | undefined {
    return this.style.alignment;
  }
  set alignment(alignment: Alignment | undefined) {
    this.style = { ...this.style, alignment };
  }

  constructor(
    readonly row: number,
    readonly col: number,
  ) {
    Object.freeze(this);
  }

  get address(): string {
    return columnLabel(this.col) + this.row;
  }

  get value(): CellValue {
    const value = this.master.#value;
    return value instanceof Date ? new Date(value) : value;
  }

  set value(value: CellValue) {
    if (value instanceof Date) {
      const year = value.getUTCFullYear();
      if (!Number.isFinite(year) || year < 1900 || year > 9999)
        throw new RangeError('Invalid date for Excel');
      this.master.#value = new Date(value);
      return;
    }
    if (typeof value === 'string') {
      checkText(value);
    } else if (value !== null && typeof value !== 'boolean' && !Number.isFinite(value)) {
      throw new TypeError('Expected text, a finite number, a Date, a boolean or null');
    }
    this.master.#value = value;
  }
}

export function checkText(value: string): void {
  if (typeof value !== 'string') throw new TypeError('Expected a string');
  if (value.length > 32_767) throw new RangeError('Cell text exceeds 32,767 characters');
  if (!value.isWellFormed()) throw new TypeError('Cell text contains an unpaired surrogate');
}
