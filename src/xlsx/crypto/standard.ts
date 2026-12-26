// Standard encryption of [MS-OFFCRYPTO] 2.3.4.5 to 2.3.4.9, with AES and SHA-1.
import { saltedHash, spunHash } from '../../core/password.js';
import { type Budget, invalid } from '../reader/budget.js';
import {
  aesKey,
  concat,
  counter,
  digest,
  ecbDecrypt,
  equal,
  packageSize,
  segments,
  type Bytes,
  type Unlock,
} from './primitives.js';

const spinCount = 50000;
const chunkSize = 65536;
const aesKeyBits = new Map([
  [0x660e, 128],
  [0x660f, 192],
  [0x6610, 256],
]);

async function deriveKey(
  password: string,
  salt: Bytes,
  keySize: number,
  budget: Budget,
): Promise<CryptoKey> {
  const first = await saltedHash('SHA-1', salt, password);
  const spun = await spunHash('SHA-1', first, spinCount, true, () => {
    budget.checkpoint();
    return true;
  });
  const hash = await digest('SHA-1', concat(new Uint8Array(spun!), counter(0)));
  // Two more hashes give enough bytes for a long key.
  async function half(fill: number) {
    const block = new Uint8Array(64).fill(fill);
    for (let i = 0; i < hash.length; i++) block[i]! ^= hash[i]!;
    return digest('SHA-1', block);
  }
  return aesKey(concat(await half(0x36), await half(0x5c)).slice(0, keySize));
}

/** Read an EncryptionInfo stream of version 2, 3 or 4 with minor version 2. */
export function readStandard(info: Bytes, budget: Budget): Unlock {
  const view = new DataView(info.buffer, info.byteOffset, info.byteLength);
  const u32 = (at: number) =>
    at + 4 <= info.length ? view.getUint32(at, true) : invalid('ARCHIVE');
  const headerSize = u32(8);
  if (headerSize < 32 || headerSize > info.length) invalid('ARCHIVE');
  const flags = u32(12);
  // Crypto API with AES inside this file. Without AES the cipher is RC4.
  if ((flags & 0x34) !== 0x24) invalid('UNSUPPORTED');
  const keyBits = aesKeyBits.get(u32(20));
  const hash = u32(24);
  if (!keyBits || u32(28) !== keyBits || (hash !== 0x8004 && hash !== 0)) invalid('UNSUPPORTED');
  const verifier = 12 + headerSize;
  if (u32(verifier) !== 16 || u32(verifier + 36) !== 20 || verifier + 72 > info.length)
    invalid('ARCHIVE');
  const salt = info.slice(verifier + 4, verifier + 20);
  const encryptedVerifier = info.slice(verifier + 20, verifier + 36);
  const encryptedHash = info.slice(verifier + 40, verifier + 72);

  return async (password, data) => {
    const key = await deriveKey(password, salt, keyBits / 8, budget);
    const expected = (await ecbDecrypt(key, encryptedHash)).subarray(0, 20);
    const actual = await digest('SHA-1', await ecbDecrypt(key, encryptedVerifier));
    if (!equal(actual, expected)) return null;
    const { size, blocks } = packageSize(data);
    const plain = new Uint8Array(size);
    await segments(Math.ceil(blocks.length / chunkSize), budget, async (i) => {
      const at = i * chunkSize;
      const chunk = await ecbDecrypt(key, blocks.subarray(at, at + chunkSize));
      plain.set(chunk.subarray(0, size - at), at);
    });
    return plain;
  };
}
