// What both encryption schemes need from Web Crypto.
import { type Budget, invalid, XlsxReadError } from '../reader/budget.js';

export type Bytes = Uint8Array<ArrayBuffer>;
export const blockSize = 16;

export function concat(a: Uint8Array, b: Uint8Array): Bytes {
  const bytes = new Uint8Array(a.length + b.length);
  bytes.set(a);
  bytes.set(b, a.length);
  return bytes;
}

export function counter(value: number): Bytes {
  const bytes = new Uint8Array(4);
  new DataView(bytes.buffer).setUint32(0, value, true);
  return bytes;
}

/** A key or an initialization vector of the needed length. */
export function fit(bytes: Uint8Array, length: number): Bytes {
  const result = new Uint8Array(length).fill(0x36);
  result.set(bytes.subarray(0, length));
  return result;
}

export async function digest(algorithm: string, bytes: Bytes): Promise<Bytes> {
  return new Uint8Array(await crypto.subtle.digest(algorithm, bytes));
}

/** Compare every byte, so that the time tells nothing about a secret. */
export function equal(a: Uint8Array, b: Uint8Array): boolean {
  let difference = a.length ^ b.length;
  for (let i = 0; i < a.length; i++) difference |= a[i]! ^ b[i]!;
  return difference === 0;
}

export async function aesKey(bytes: Bytes): Promise<CryptoKey> {
  try {
    return await crypto.subtle.importKey('raw', bytes, 'AES-CBC', false, ['encrypt', 'decrypt']);
  } catch {
    // Browsers can lack a key size, mostly 192 bits.
    throw new XlsxReadError('UNSUPPORTED', undefined, `No AES-${bytes.length * 8} in Web Crypto`);
  }
}

// Office does not pad, and Web Crypto insists on it. These two add and remove
// the block of padding. The data has a whole number of blocks.
export async function cbcEncrypt(key: CryptoKey, iv: Bytes, data: Bytes): Promise<Bytes> {
  const padded = await crypto.subtle.encrypt({ name: 'AES-CBC', iv }, key, data);
  return new Uint8Array(padded, 0, data.length);
}

export async function cbcDecrypt(key: CryptoKey, iv: Bytes, data: Bytes): Promise<Bytes> {
  if (!data.length || data.length % blockSize) invalid('ARCHIVE');
  // A block that decrypts to a full block of padding after the last one.
  const last = data.slice(-blockSize);
  const padding = await crypto.subtle.encrypt({ name: 'AES-CBC', iv: last }, key, new Uint8Array());
  const input = concat(data, new Uint8Array(padding));
  return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-CBC', iv }, key, input));
}

/** ECB is CBC without the chain, so take the previous block out again. */
export async function ecbDecrypt(key: CryptoKey, data: Bytes): Promise<Bytes> {
  const plain = await cbcDecrypt(key, new Uint8Array(blockSize), data);
  for (let i = blockSize; i < plain.length; i++) plain[i]! ^= data[i - blockSize]!;
  return plain;
}

// Enough to keep the threads of Web Crypto busy, without a promise per segment.
const concurrency = 32;
/** Run a task for each segment, a few at a time. */
export async function segments(
  count: number,
  budget: Budget | undefined,
  task: (index: number) => Promise<void>,
): Promise<void> {
  for (let start = 0; start < count; start += concurrency) {
    budget?.checkpoint();
    const size = Math.min(concurrency, count - start);
    await Promise.all(Array.from({ length: size }, (_, i) => task(start + i)));
  }
}

/** The size in front of an encrypted package, which the data must be able to hold. */
export function packageSize(data: Bytes): { size: number; blocks: Bytes } {
  if (data.length < 8) invalid('ARCHIVE');
  const declared = new DataView(data.buffer, data.byteOffset).getBigUint64(0, true);
  if (declared > BigInt(data.length - 8)) invalid('ARCHIVE');
  const size = Number(declared);
  const length = Math.ceil(size / blockSize) * blockSize;
  if (length > data.length - 8) invalid('ARCHIVE');
  return { size, blocks: data.subarray(8, 8 + length) };
}

/** Takes a password and the EncryptedPackage stream. Null means a wrong password. */
export type Unlock = (password: string, data: Bytes) => Promise<Bytes | null>;
