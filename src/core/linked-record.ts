// A second record for the same data. Callers can tell the two apart, but every edit
// reaches the original. Own accessors instead of a proxy keep structuredClone, a
// spread and a deep comparison working, which then see plain values.
const originals = new WeakMap<object, object>();
const accessors = new Map<PropertyKey, PropertyDescriptor>();

function accessor(key: PropertyKey): PropertyDescriptor {
  let found = accessors.get(key);
  if (!found) {
    found = {
      get(this: object) {
        return Reflect.get(originals.get(this)!, key);
      },
      set(this: object, value: unknown) {
        Reflect.set(originals.get(this)!, key, value);
        Object.defineProperty(this, key, { enumerable: true, configurable: false });
      },
    };
    accessors.set(key, found);
  }
  return found;
}

/** Link the fields of the original and others that can still be added. An existing
 * field cannot be deleted from the link, which would not reach the original. */
export function linkRecord<T extends object>(
  original: T,
  optional: readonly string[],
  special: { readonly [Key in keyof T]?: PropertyDescriptor },
): T {
  const link = {} as T;
  originals.set(link, original);
  for (const key of new Set([...Object.keys(original), ...optional])) {
    const present = Object.hasOwn(original, key);
    Object.defineProperty(link, key, {
      ...(special[key as keyof T] ?? accessor(key)),
      enumerable: present,
      configurable: !present,
    });
  }
  return link;
}

/** Link the items of an array. Its length is fixed. */
export function linkArray<T>(original: T[]): T[] {
  const link: T[] = [];
  originals.set(link, original);
  for (let i = 0; i < original.length; i++)
    Object.defineProperty(link, i, { ...accessor(i), enumerable: true, configurable: false });
  return Object.preventExtensions(link);
}
