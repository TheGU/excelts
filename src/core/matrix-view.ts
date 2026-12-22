import { MAX_ROWS } from './address.js';

// Array indices are one-based spreadsheet coordinates. Both levels
// resolve entries lazily and delegate edits to the named range registry.
interface Edits<T> {
  indices(): Iterable<number>;
  resize(length: number): void;
  write(index: number, value: T | undefined): void;
}

function index(key: string | symbol): number | undefined {
  return typeof key === 'string' && /^(?:0|[1-9]\d*)$/.test(key) ? Number(key) : undefined;
}

export function matrixView<T>(
  extent: () => number,
  lookup: (index: number) => T | undefined,
  edits: Edits<T>,
): (T | undefined)[] {
  // Deleting a point leaves a hole and preserves the observed array length.
  let length = 0;
  function size(array: (T | undefined)[]) {
    length = Math.max(length, array.length, extent());
    return length;
  }
  function read(key: string | symbol) {
    const n = index(key);
    if (!n || n > MAX_ROWS) return undefined;
    const value = lookup(n);
    if (value !== undefined) length = Math.max(length, n + 1);
    return value;
  }
  const handler: ProxyHandler<(T | undefined)[]> = {
    get(array, key, receiver) {
      if (key === 'length' && Reflect.getOwnPropertyDescriptor(array, key)?.writable) {
        return size(array);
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
      return { ...Reflect.getOwnPropertyDescriptor(array, key), value: size(array) };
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
      length = value;
      return true;
    }
    const n = index(key);
    if (n === undefined) return Reflect.set(array, key, value);
    edits.write(n, value);
    length = Math.max(length, n + 1);
    return true;
  };
  handler.deleteProperty = (array, key) => {
    const n = index(key);
    if (n === undefined) return Reflect.deleteProperty(array, key);
    read(key);
    edits.write(n, undefined);
    return true;
  };
  return new Proxy<(T | undefined)[]>([], handler);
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
