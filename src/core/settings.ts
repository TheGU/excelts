import { copyColor, type Color } from './style.js';
import { checkText } from './value.js';

/** An `argb` or `theme` color, as in a cell font. */
export interface DrawingColor {
  readonly argb?: string | undefined;
  readonly theme?: number | undefined;
  /** From -1 for black to 1 for white. */
  readonly tint?: number | undefined;
}
/** Reads a set value. `name` is its place in the options, such as `series[0].name`. */
export type Reader<T> = (value: unknown, name: string) => T;
type Readers<T> = { readonly [K in keyof T]-?: Reader<NonNullable<T[K]>> };

/** Checks the options of a drawing object. `noun` names the object in errors. */
export function settingsReader(noun: string) {
  const invalid = (name: string, reason: string) => `Invalid ${noun} setting ${name}: ${reason}`;

  /** Copies the settings of a record. An unknown one throws, since the chart would lack it.
   * null and undefined mean that a setting is not set. */
  function settings<T extends object>(
    value: unknown,
    name: string,
    readers: Readers<T>,
  ): Partial<T> {
    if (value === null || typeof value !== 'object' || Array.isArray(value))
      throw new TypeError(invalid(name || 'options', 'expected an object'));
    const input = value as Partial<Record<string, unknown>>;
    const prefix = name && name + '.';
    for (const key in input)
      if (!Object.hasOwn(readers, key) && input[key] != null)
        throw new TypeError(`Unknown ${noun} setting ${prefix}${key}`);
    const result: Partial<T> = {};
    for (const key of Object.keys(readers) as (keyof T & string)[]) {
      const item = input[key];
      if (item != null) result[key] = readers[key](item, prefix + key);
    }
    return Object.freeze(result);
  }
  function needed<T extends object, K extends keyof T & string>(
    record: Partial<T>,
    name: string,
    keys: readonly K[],
  ): Partial<T> & Pick<T, K> {
    for (const key of keys)
      if (record[key] === undefined)
        throw new TypeError(`Missing ${noun} setting ${name && name + '.'}${key}`);
    return record as Partial<T> & Pick<T, K>;
  }
  /** Runs a check that does not know the name of the setting. */
  function checked<T>(name: string, check: () => T): T {
    try {
      return check();
    } catch (error) {
      const reason = error instanceof Error ? error.message : String(error);
      const Kind = error instanceof TypeError ? TypeError : RangeError;
      throw new Kind(invalid(name, reason), { cause: error });
    }
  }

  const text: Reader<string> = (value, name) => {
    if (typeof value !== 'string') throw new TypeError(invalid(name, 'expected a string'));
    checked(name, () => checkText(value));
    return value;
  };
  const flag: Reader<boolean> = (value, name) => {
    if (typeof value !== 'boolean') throw new TypeError(invalid(name, 'expected true or false'));
    return value;
  };
  const number: Reader<number> = (value, name) => {
    if (typeof value !== 'number') throw new TypeError(invalid(name, 'expected a number'));
    if (!Number.isFinite(value)) throw new RangeError(invalid(name, 'expected a finite number'));
    return value;
  };
  const positive: Reader<number> = (value, name) => {
    const result = number(value, name);
    if (result <= 0) throw new RangeError(invalid(name, 'expected a number above zero'));
    return result;
  };
  function oneOf<T extends string>(items: readonly T[], value: unknown, name: string): T {
    const found = items.find((item) => item === value);
    if (found !== undefined) return found;
    const Kind = typeof value === 'string' ? RangeError : TypeError;
    throw new Kind(invalid(name, 'expected ' + items.join(', ')));
  }
  const color: Reader<DrawingColor> = (value, name) => {
    const given = settings<DrawingColor>(value, name, { argb: text, theme: number, tint: number });
    const copy = checked(name, () => copyColor(given as Color));
    if (copy.argb === undefined && copy.theme === undefined)
      throw new RangeError(invalid(name, 'expected argb or theme'));
    return copy;
  };

  return { invalid, settings, needed, checked, text, flag, number, positive, oneOf, color };
}
