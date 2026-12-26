/** Make a record read-only for the callers that hold it. In contrast to a frozen one, `renew`
 * can still replace the open fields, so that callers keep the same object after an edit. */
export function heldRecord<T extends object>(record: T, ...open: (keyof T & string)[]): T {
  const names = new Set<string>(open);
  for (const key of Object.keys(record))
    Object.defineProperty(record, key, { writable: false, configurable: names.has(key) });
  return Object.preventExtensions(record);
}
export function renew<T extends object>(record: T, fields: Partial<T>): void {
  for (const [key, value] of Object.entries(fields)) Object.defineProperty(record, key, { value });
}
