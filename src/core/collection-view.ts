// Keep live collection reads without allowing writes to bypass validation.
export function readOnlyView<T extends object>(source: T): Readonly<T> {
  return new Proxy(source, {
    set: () => false,
    deleteProperty: () => false,
    defineProperty: () => false,
    setPrototypeOf: () => false,
    preventExtensions: () => false,
  });
}
