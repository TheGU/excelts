// Project one editable copy per source object within a model transfer.
// Pass an existing map when the same value can occur in several kinds of record.
export function mapOnce<T extends object, U extends object = T>(
  project: (value: T) => U,
  copies = new WeakMap<T, U>(),
) {
  return (value: T): U => {
    const previous = copies.get(value);
    if (previous) return previous;
    const copy = project(value);
    copies.set(value, copy);
    return copy;
  };
}
