// Adapt public promises only. Internal algorithms keep native async semantics.
let Provider: PromiseConstructor = Promise;

export function useProvider(value: PromiseConstructor): void {
  if (
    typeof value !== 'function' ||
    typeof value.prototype?.then !== 'function' ||
    typeof value.resolve !== 'function'
  )
    throw new TypeError('Expected a Promise constructor');
  Provider = value;
}
export function adapt<T>(promise: Promise<T>): Promise<T> {
  if (Provider === Promise) return promise;
  return new Provider<T>((resolve, reject) => promise.then(resolve, reject));
}
export function promised<Args extends unknown[], T>(fn: (...args: Args) => Promise<T>) {
  return (...args: Args) => adapt(fn(...args));
}
