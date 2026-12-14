import { columnLabel } from './address.js';

export type CellValue = string | number | boolean | Date | null;

export class Cell {
  #value: CellValue = null;
  #numFmt: string | undefined;

  get numFmt(): string | undefined {
    return this.#numFmt;
  }
  set numFmt(value: string | undefined) {
    if (value !== undefined) {
      checkText(value);
      if (!value || value.length > 255)
        throw new RangeError('Expected a format code of 1 to 255 characters');
    }
    this.#numFmt = value;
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
    return this.#value instanceof Date ? new Date(this.#value) : this.#value;
  }

  set value(value: CellValue) {
    if (value instanceof Date) {
      const year = value.getUTCFullYear();
      if (!Number.isFinite(year) || year < 1900 || year > 9999)
        throw new RangeError('Invalid date for Excel');
      this.#value = new Date(value);
      return;
    }
    if (typeof value === 'string') {
      checkText(value);
    } else if (value !== null && typeof value !== 'boolean' && !Number.isFinite(value)) {
      throw new TypeError('Expected text, a finite number, a Date, a boolean or null');
    }
    this.#value = value;
  }
}

export function checkText(value: string): void {
  if (typeof value !== 'string') throw new TypeError('Expected a string');
  if (value.length > 32_767) throw new RangeError('Cell text exceeds 32,767 characters');
  if (!value.isWellFormed()) throw new TypeError('Cell text contains an unpaired surrogate');
}
