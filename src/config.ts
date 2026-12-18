import { useProvider } from './promise.js';

/** Select a Promise implementation for future public async operations. Pass Promise to reset. */
export function setValue(key: 'promise', value: PromiseConstructor): void {
  if (key !== 'promise') throw new RangeError('Unknown ExcelTS configuration key');
  useProvider(value);
}
