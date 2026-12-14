import { columnLabel } from './address.js';

export type CellValue = string | number | boolean | null;

export class Cell {
  #value: CellValue = null;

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
    return this.#value;
  }

  set value(value: CellValue) {
    if (typeof value === 'string') {
      checkText(value);
    } else if (value !== null && typeof value !== 'boolean' && !Number.isFinite(value)) {
      throw new TypeError('Expected text, a finite number, a boolean or null');
    }
    this.#value = value;
  }
}

export function checkText(value: string): void {
  if (typeof value !== 'string') throw new TypeError('Expected a string');
  if (value.length > 32_767) throw new RangeError('Cell text exceeds 32,767 characters');
  if (!value.isWellFormed()) throw new TypeError('Cell text contains an unpaired surrogate');
}
