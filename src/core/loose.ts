// ExcelJS takes loose JavaScript values for its settings. null means unset,
// a numeric string means its number and 0 or 1 mean a flag. Callers still
// validate the result, so any other value stays an error.
export function looseNumber(value: unknown): number | undefined {
  if (value === null) return undefined;
  if (typeof value === 'string' && value.trim() && Number.isFinite(Number(value)))
    return Number(value);
  return value as number | undefined;
}

export function looseFlag(value: unknown): boolean | undefined {
  if (value === null) return undefined;
  return value === 0 || value === 1 ? value === 1 : (value as boolean | undefined);
}

// ExcelJS reads a field through the prototype chain, as class instances and
// Object.create records need. The root prototype stays out, so a key such as
// "toString" stays harmless, and so does the "constructor" of a class.
export function hasField(record: object, key: PropertyKey): boolean {
  if (Object.hasOwn(record, key)) return true;
  if (key === 'constructor') return false;
  let proto = Object.getPrototypeOf(record) as object | null;
  while (proto && Object.getPrototypeOf(proto)) {
    if (Object.hasOwn(proto, key)) return true;
    proto = Object.getPrototypeOf(proto) as object | null;
  }
  return false;
}
