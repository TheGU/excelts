export type Scalar = string | number | boolean | Date;

export interface CellFormulaValue {
  readonly formula: string;
  readonly result?: Scalar;
}

export interface CellHyperlinkValue {
  readonly text: string;
  readonly hyperlink: string;
  readonly tooltip?: string;
}

export type CellValue = Scalar | CellFormulaValue | CellHyperlinkValue | null;

export function checkText(value: string): void {
  if (typeof value !== 'string') throw new TypeError('Expected a string');
  if (value.length > 32_767) throw new RangeError('Cell text exceeds 32,767 characters');
  if (!value.isWellFormed()) throw new TypeError('Cell text contains an unpaired surrogate');
}

function scalar(value: Scalar): Scalar {
  if (value instanceof Date) {
    const year = value.getUTCFullYear();
    if (!Number.isFinite(year) || year < 1900 || year > 9999)
      throw new RangeError('Invalid date for Excel');
    return new Date(value);
  }
  if (typeof value === 'string') checkText(value);
  else if (typeof value !== 'boolean' && !Number.isFinite(value))
    throw new TypeError('Expected text, a finite number, a Date or a boolean');
  return value;
}

export function snapshotValue(value: CellValue): CellValue {
  if (value === null) return null;
  if (typeof value !== 'object' || value instanceof Date) return scalar(value);
  if ('formula' in value && Object.hasOwn(value, 'formula') && !('hyperlink' in value)) {
    const { formula, result } = value;
    checkText(formula);
    if (!formula.trim() || formula.trimStart().startsWith('=') || formula.length > 8192)
      throw new RangeError(
        'Provide a formula without a leading equals sign, up to 8192 characters',
      );
    return Object.freeze(result === undefined ? { formula } : { formula, result: scalar(result) });
  }
  if ('hyperlink' in value && Object.hasOwn(value, 'hyperlink') && !('formula' in value)) {
    const { text, hyperlink, tooltip } = value;
    checkText(text);
    checkText(hyperlink);
    if (tooltip !== undefined) checkText(tooltip);
    if (!/^(?:https?:\/\/|mailto:)[^\s\p{Cc}]+$/iu.test(hyperlink) || !URL.canParse(hyperlink))
      throw new TypeError('Expected an HTTP, HTTPS or mailto link');
    return Object.freeze(
      tooltip === undefined ? { text, hyperlink } : { text, hyperlink, tooltip },
    );
  }
  throw new TypeError('Expected a formula or hyperlink object');
}

// A frozen Date is still mutable through setTime and related methods.
export function readValue(value: CellValue): CellValue {
  if (value instanceof Date) return new Date(value);
  if (value && typeof value === 'object' && 'formula' in value && value.result instanceof Date)
    return Object.freeze({ formula: value.formula, result: new Date(value.result) });
  return value;
}
