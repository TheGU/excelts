import { MAX_ROWS } from './address.js';

// Array indices are one-based spreadsheet coordinates. Both levels
// resolve entries lazily and delegate edits to the named range registry.
interface Edits<T> {
  indices(): Iterable<number>;
  reverse(last: number): void;
  copyWithin(target: number, source: number, count: number): void;
  fill(first: number, last: number, value: T | undefined): void;
  snapshot?(index: number): T | undefined;
  splice(start: number, remove: number, values: readonly (T | undefined)[]): void;
  resize(length: number): void;
  write(index: number, value: T | undefined): void;
}

interface ViewOperations {
  snapshot(index: number): unknown;
  reverse: Edits<unknown>['reverse'];
  copyWithin: Edits<unknown>['copyWithin'];
  fill: Edits<unknown>['fill'];
  splice: Edits<unknown>['splice'];
}
const views = new WeakMap<object, ViewOperations>();

function offsetWithin(length: number, index: number) {
  const offset = Math.trunc(index) || 0;
  return offset < 0 ? Math.max(length + offset, 0) : Math.min(offset, length);
}

// Skip the fixed middle slot. Reversing a row with any other populated
// coordinate would put a named address at the wrong index.
function reverse(this: unknown[]) {
  const view = views.get(this);
  if (!view) return Array.prototype.reverse.call(this);
  const last = this.length - 1;
  if (last > 0) view.reverse(last);
  return this;
}

// The native method can delete an earlier destination before discovering
// that a later address belongs to another coordinate. Stage the interval.
function copyWithin(this: unknown[], target: number, start: number, end?: number) {
  const view = views.get(this);
  if (!view) return Reflect.apply(Array.prototype.copyWithin, this, arguments);
  const length = this.length;
  const to = offsetWithin(length, target);
  const from = offsetWithin(length, start);
  const limit = end === undefined ? length : offsetWithin(length, end);
  const count = Math.min(limit - from, length - to);
  if (count > 0 && to !== from) view.copyWithin(to, from, count);
  return this;
}

// Capture the bounds once, then edit the entire interval. Clearing index
// zero leaves the reserved hole untouched, even on a full grid clear.
function fill(this: unknown[], value: unknown, start = 0, end?: number) {
  const view = views.get(this);
  if (!view) return Reflect.apply(Array.prototype.fill, this, arguments);
  const length = this.length;
  const first = offsetWithin(length, start);
  const limit = end === undefined ? length : offsetWithin(length, end);
  if (limit <= first) return this;
  if (!first && value !== undefined) throw new RangeError('Matrix indices start at one');
  if (limit > 1) view.fill(Math.max(first, 1), limit - 1, value);
  // A bound or input getter may have shortened the receiver. As with an
  // indexed write, extend it through the last destination in that case.
  if (limit > this.length) this.length = limit;
  return this;
}

// Slot zero is always a hole. Removing it shifts the first real slot to
// zero, so that slot must also be empty before we can move the rest.
function shift(this: unknown[]) {
  const view = views.get(this);
  if (!view) return Array.prototype.shift.call(this);
  if (this.length <= 1) {
    if (this.length) this.length = 0;
    return;
  }
  if (1 in this) throw new RangeError('Matrix indices start at one');
  view.splice(1, 1, []);
}

function unshift(this: unknown[], ...items: unknown[]): number {
  const view = views.get(this);
  if (!view) return Reflect.apply(Array.prototype.unshift, this, items);
  const length = this.length;
  if (!items.length) return length;
  if (!length) return initialize(this, view, items);
  if (items[0] !== undefined) throw new RangeError('Matrix indices start at one');
  // The incoming placeholder becomes the new zero. The old zero moves
  // behind the inserted entries, just before the previous first row or cell.
  const values = items.slice(1);
  values.push(undefined);
  view.splice(1, 0, values);
  return length + items.length;
}

function initialize(receiver: unknown[], view: ViewOperations, items: unknown[]) {
  if (items[0] !== undefined) throw new RangeError('Matrix indices start at one');
  if (items.length > 1) view.splice(1, 0, items.slice(1));
  receiver.length = items.length;
  return items.length;
}

// Native push writes each index immediately. Stage all entries through the
// same validated edit as splice, including when a later getter can throw.
function push(this: unknown[], ...items: unknown[]): number {
  const view = views.get(this);
  if (!view) return Reflect.apply(Array.prototype.push, this, items);
  const start = this.length;
  if (!items.length) return start;
  if (!start) return initialize(this, view, items);
  view.splice(start, 0, items);
  return start + items.length;
}

// Native pop reads a live row view and then truncates it. Capture the
// removed row first. Use the receiver so borrowed calls work on other grids.
function pop(this: unknown[]) {
  const snapshot = views.get(this)?.snapshot;
  if (!snapshot) return Array.prototype.pop.call(this);
  const last = this.length - 1;
  if (last < 0) return;
  const removed = last ? snapshot(last) : undefined;
  this.length = last;
  return removed;
}

// Capture removed records while the original names still exist. Delegate
// shifts to the registry instead of moving individual live row handles.
function splice(this: unknown[], start?: number, deleteCount?: number, ...items: unknown[]) {
  const view = views.get(this);
  if (!view) return Reflect.apply(Array.prototype.splice, this, arguments);
  if (!arguments.length) return [];
  const length = this.length;
  const first = offsetWithin(length, start ?? 0);
  const remaining = length - first;
  const requested = arguments.length === 1 ? remaining : Math.trunc(deleteCount ?? 0) || 0;
  const count = Math.min(remaining, Math.max(0, requested));
  if (!items.length && !count) return [];
  const truncate = items.length === 0 && count === remaining;
  const removed = new Array<unknown>(count);
  for (let i = Math.max(1, first); i < first + count; i++) {
    const value = view.snapshot(i);
    if (value !== undefined) removed[i - first] = value;
  }
  if (truncate) this.length = first;
  else view.splice(first, count, items);
  return removed;
}

const methods = { reverse, copyWithin, fill, push, pop, splice, shift, unshift };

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
      if (Object.hasOwn(methods, key) && !Object.hasOwn(array, key))
        return methods[key as keyof typeof methods];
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
  views.set(view, {
    reverse: edits.reverse,
    copyWithin: edits.copyWithin,
    snapshot: edits.snapshot ?? lookup,
    fill: edits.fill,
    splice: edits.splice,
  });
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
