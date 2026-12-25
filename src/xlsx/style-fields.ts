import { copyStyle, type CellStyle } from '../core/style.js';
import { optional } from './reader/budget.js';
import { decodeText } from './xml.js';

/** Keep the fields of an imported style component that the model supports. */
export function supported<K extends Exclude<keyof CellStyle, 'numFmt'>>(
  key: K,
  value: CellStyle[K],
): CellStyle[K] {
  if (!value) return undefined;
  const check = (input: object) => optional(() => copyStyle({ [key]: input })[key]);
  const whole = check(value);
  if (whole) return whole;
  const fields = Object.entries(value).filter(([name, field]) => check({ [name]: field }));
  return fields.length ? check(Object.fromEntries(fields)) : undefined;
}

export function readFormatCode(text: string): string | undefined {
  return optional(() => copyStyle({ numFmt: decodeText(text) }).numFmt);
}
