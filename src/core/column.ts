import type { Worksheet } from './worksheet.js';
import { columnLabel } from './address.js';
import { checkText } from './value.js';

export interface ColumnDefinition {
  readonly key?: string | undefined;
  readonly header?: string | undefined;
  readonly width?: number | undefined;
}

export class Column {
  readonly key: string | undefined;
  readonly header: string | undefined;
  #width: number | undefined;

  readonly #sheet: Worksheet;
  get worksheet(): Worksheet {
    return this.#sheet;
  }
  constructor(
    worksheet: Worksheet,
    readonly number: number,
    definition: ColumnDefinition = {},
  ) {
    this.#sheet = worksheet;
    this.key = definition.key;
    this.header = definition.header;
    if (this.key !== undefined && (typeof this.key !== 'string' || !this.key)) {
      throw new RangeError('Invalid column key');
    }
    if (this.header !== undefined) checkText(this.header);
    this.width = definition.width;
    Object.freeze(this);
  }

  get letter(): string {
    return columnLabel(this.number);
  }

  get width(): number | undefined {
    return this.#width;
  }

  set width(value: number | undefined) {
    if (value !== undefined && (!Number.isFinite(value) || value <= 0 || value > 255)) {
      throw new RangeError('Column width must be greater than 0 and at most 255');
    }
    this.#width = value;
  }
}
