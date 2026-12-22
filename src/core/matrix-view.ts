import { MAX_ROWS } from './address.js';

// Array indices are one-based spreadsheet coordinates. Both levels
// resolve entries lazily and delegate edits to the named range registry.
interface Edits<T> {
  indices(): Iterable<number>;
  snapshot?(index: number): T | undefined;
  replace?(start: number, values: readonly unknown[]): void;
  resize(length: number): void;
  write(index: number, value: T | undefined): void;
}

// Native pop reads a live row view and then truncates it. Capture the
// removed row first. Use the receiver so borrowed calls work on other grids.
interface ViewOperations {
  snapshot(index: number): unknown;
  replace: Edits<unknown>['replace'];
}
const views = new WeakMap<object, ViewOperations>();
function pop(this: unknown[]) {
  const snapshot = views.get(this)?.snapshot;
  if (!snapshot) return Array.prototype.pop.call(this);
  const last = this.length - 1;
  if (last < 0) return;
  const removed = last ? snapshot(last) : undefined;
  this.length = last;
  return removed;
}

// Tail deletions and equal-count replacements leave later coordinates
// unchanged. Capture removed records while the original names still exist.
function splice(this: unknown[], start?: number, deleteCount?: number, ...items: unknown[]) {
  const view = views.get(this);
  if (!view || (items.length && !view.replace))
    return Reflect.apply(Array.prototype.splice, this, arguments);
  if (!arguments.length) return [];
  const length = this.length;
  const offset = Math.trunc(start ?? 0) || 0;
  const first = offset < 0 ? Math.max(length + offset, 0) : Math.min(offset, length);
  const remaining = length - first;
  const requested = arguments.length === 1 ? remaining : Math.trunc(deleteCount ?? 0) || 0;
  const count = Math.min(remaining, Math.max(0, requested));
  if (!items.length && !count) return [];
  const replace = items.length === count ? view.replace : undefined;
  const truncate = items.length === 0 && count === remaining;
  if (!replace && !truncate) return Array.prototype.splice.call(this, first, count, ...items);
  const removed = new Array<unknown>(count);
  for (let i = Math.max(1, first); i < first + count; i++) {
    const value = view.snapshot(i);
    if (value !== undefined) removed[i - first] = value;
  }
  if (replace) replace(first, items);
  else this.length = first;
  return removed;
}

function index(key: string | symbol): number | undefined {
  return typeof key === 'string' && /^(?:0|[1-9]\d*)$/.test(key) ? Number(key) : undefined;
}

export function matrixView<T>(
  extent: () => number,
  lookup: (index: number) => T | undefined,
  edits: Edits<T>,
): (T | undefined)[] {
  // Length belongs to the grid so newly obtained views see the same holes.
  function read(key: string | symbol) {
    const n = index(key);
    if (!n || n > MAX_ROWS) return undefined;
    return lookup(n);
  }
  const handler: ProxyHandler<(T | undefined)[]> = {
    get(array, key, receiver) {
      if (key === 'pop' && !Object.hasOwn(array, key)) return pop;
      if (key === 'splice' && !Object.hasOwn(array, key)) return splice;
      if (key === 'length' && Reflect.getOwnPropertyDescriptor(array, key)?.writable) {
        return extent();
      }
      return Reflect.has(array, key) ? Reflect.get(array, key, receiver) : read(key);
    },
    has(array, key) {
      return Reflect.has(array, key) || read(key) !== undefined;
    },
  };
  // Keep virtual indices configurable. An own numeric property on the
  // backing array would mask subsequent changes to the named ranges.
  handler.ownKeys = (array) => {
    const keys: (string | symbol)[] = Array.from(edits.indices(), String);
    return keys.concat(Reflect.ownKeys(array));
  };
  handler.getOwnPropertyDescriptor = (array, key) => {
    if (key === 'length')
      return { ...Reflect.getOwnPropertyDescriptor(array, key), value: extent() };
    const value = read(key);
    return value === undefined
      ? Reflect.getOwnPropertyDescriptor(array, key)
      : { configurable: true, enumerable: true, writable: true, value };
  };
  handler.preventExtensions = () => false;
  handler.defineProperty = (array, key, descriptor) =>
    index(key) === undefined && key !== 'length' && Reflect.defineProperty(array, key, descriptor);
  handler.set = (array, key, value) => {
    if (key === 'length') {
      edits.resize(value);
      return true;
    }
    const n = index(key);
    if (n === undefined) return Reflect.set(array, key, value);
    edits.write(n, value);
    if (n >= extent()) edits.resize(n + 1);
    return true;
  };
  handler.deleteProperty = (array, key) => {
    const n = index(key);
    if (n === undefined) return Reflect.deleteProperty(array, key);
    edits.write(n, undefined);
    return true;
  };
  const view = new Proxy<(T | undefined)[]>([], handler);
  views.set(view, { snapshot: edits.snapshot ?? lookup, replace: edits.replace });
  return view;
}

// Expose dictionary lookups without materializing every matrix or grid during
// enumeration. The owner controls membership, including names like __proto__.
export function registryView<T>(
  keys: () => Iterable<string>,
  has: (key: string) => boolean,
  lookup: (key: string) => T | undefined,
): Readonly<Record<string, T>> {
  return new Proxy(Object.create(null), {
    get: (_, key) => (typeof key === 'string' ? lookup(key) : undefined),
    has: (_, key) => typeof key === 'string' && has(key),
    ownKeys: () => Array.from(keys()),
    getOwnPropertyDescriptor(_, key) {
      if (typeof key !== 'string' || !has(key)) return undefined;
      return { enumerable: true, configurable: true, get: () => lookup(key) };
    },
    set: () => false,
    defineProperty: () => false,
    deleteProperty: () => false,
    preventExtensions: () => false,
    setPrototypeOf: () => false,
  });
}
