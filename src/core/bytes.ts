// Use the built-in typed array accessors to read the actual view. A different
// window has its own prototypes, and an input can shadow its public lengths.
const typedArray: object = Object.getPrototypeOf(Uint8Array.prototype);

export function byteChunk(value: unknown): Uint8Array | undefined {
  if (
    !ArrayBuffer.isView(value) ||
    Reflect.get(typedArray, Symbol.toStringTag, value) !== 'Uint8Array'
  )
    return undefined;
  const buffer: ArrayBufferLike = Reflect.get(typedArray, 'buffer', value);
  const offset: number = Reflect.get(typedArray, 'byteOffset', value);
  const length: number = Reflect.get(typedArray, 'byteLength', value);
  return new Uint8Array(buffer, offset, length);
}

// Only APIs that explicitly accept raw ArrayBuffer inputs use this path.
// Rewrap the storage here. Callers check their budgets before making a copy.
export function byteView(value: unknown): Uint8Array | undefined {
  if (ArrayBuffer.isView(value)) return byteChunk(value);
  if (!value || typeof value !== 'object') return undefined;
  try {
    Reflect.get(ArrayBuffer.prototype, 'byteLength', value);
  } catch {
    return undefined;
  }
  return new Uint8Array(value as ArrayBuffer);
}
