// Agile encryption of [MS-OFFCRYPTO] 2.3.4.10 to 2.3.4.15.
import { base64, maxSpinCount, saltedHash, spunHash } from '../../core/password.js';
import { type Budget, invalid, XlsxReadError } from '../reader/budget.js';
import type { XmlNode } from '../reader/node.js';
import { parseXml } from '../reader/xml.js';
import {
  aesKey,
  blockSize,
  cbcDecrypt,
  cbcEncrypt,
  concat,
  counter,
  digest,
  equal,
  fit,
  packageSize,
  segments,
  type Bytes,
  type Unlock,
} from './primitives.js';

const namespace = 'http://schemas.microsoft.com/office/2006/encryption';
const passwordEncryptor = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password';
const segmentSize = 4096;
// The purpose of each derived key or initialization vector.
const blocks = {
  verifierInput: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79],
  verifierHash: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e],
  secretKey: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
  hmacKey: [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6],
  hmacValue: [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33],
} as const;
const hashes = new Map([
  ['SHA1', { name: 'SHA-1', size: 20 }],
  ['SHA256', { name: 'SHA-256', size: 32 }],
  ['SHA384', { name: 'SHA-384', size: 48 }],
  ['SHA512', { name: 'SHA-512', size: 64 }],
]);

interface Cipher {
  hash: string;
  hashSize: number;
  keySize: number;
  salt: Bytes;
}

const unsupported = (): never => invalid('UNSUPPORTED');
const broken = (): never => invalid('ARCHIVE');

function element(parent: XmlNode, name: string, uri = namespace): XmlNode | undefined {
  return parent.children.find((node) => node.name === name && node.uri === uri);
}
function integer(node: XmlNode, name: string): number {
  const text = node.attrs[name];
  if (text === undefined || !/^\d{1,10}$/.test(text)) return broken();
  return Number(text);
}
function binary(node: XmlNode, name: string): Bytes {
  let text: string;
  try {
    text = atob(node.attrs[name] ?? broken());
  } catch {
    return broken();
  }
  return Uint8Array.from(text, (char) => char.charCodeAt(0));
}
/** Encrypted bytes of at least the needed length. */
function sealed(node: XmlNode, name: string, least: number): Bytes {
  const bytes = binary(node, name);
  if (bytes.length < least || !bytes.length || bytes.length % blockSize) broken();
  return bytes;
}
function cipher(node: XmlNode): Cipher {
  const { cipherAlgorithm, cipherChaining, hashAlgorithm = '' } = node.attrs;
  const hash = hashes.get(hashAlgorithm);
  if (cipherAlgorithm !== 'AES' || cipherChaining !== 'ChainingModeCBC' || !hash)
    return unsupported();
  const keyBits = integer(node, 'keyBits');
  if (![128, 192, 256].includes(keyBits) || integer(node, 'blockSize') !== blockSize) unsupported();
  if (integer(node, 'hashSize') !== hash.size) unsupported();
  const salt = binary(node, 'saltValue');
  if (!salt.length || salt.length > 65536 || salt.length !== integer(node, 'saltSize')) broken();
  return { hash: hash.name, hashSize: hash.size, keySize: keyBits / 8, salt };
}

/** The vector for one use of the secret key. */
async function vector({ hash, salt }: Cipher, block: ArrayLike<number>): Promise<Bytes> {
  return fit(await digest(hash, concat(salt, Uint8Array.from(block))), blockSize);
}

/** The keys that the password gives, one for each purpose. */
async function passwordKeys(
  { hash, keySize, salt }: Cipher,
  password: string,
  spinCount: number,
  proceed: () => boolean,
) {
  const first = await saltedHash(hash, salt, password);
  const spun = new Uint8Array((await spunHash(hash, first, spinCount, true, proceed)) ?? broken());
  return async (block: readonly number[]) =>
    aesKey(fit(await digest(hash, concat(spun, Uint8Array.from(block))), keySize));
}

async function hmac(hash: string, key: Bytes, data: Bytes): Promise<Bytes> {
  const imported = await crypto.subtle.importKey('raw', key, { name: 'HMAC', hash }, false, [
    'sign',
  ]);
  return new Uint8Array(await crypto.subtle.sign('HMAC', imported, data));
}

/** Read the XML that follows the version of an EncryptionInfo stream. */
export function readAgile(xml: Uint8Array, budget: Budget): Unlock {
  const root = parseXml(xml, budget);
  if (root.name !== 'encryption' || root.uri !== namespace) broken();
  const keyData = cipher(element(root, 'keyData') ?? broken());
  const encryptors = element(root, 'keyEncryptors') ?? broken();
  const encryptor = encryptors.children.find(
    (node) => node.name === 'keyEncryptor' && node.attrs.uri === passwordEncryptor,
  );
  // A file can also be locked with a certificate only.
  const node = encryptor && element(encryptor, 'encryptedKey', passwordEncryptor);
  if (!node) return unsupported();
  const key = cipher(node);
  const spinCount = integer(node, 'spinCount');
  if (spinCount > maxSpinCount)
    throw new XlsxReadError('LIMIT', undefined, 'The password spin count is too large');
  const verifierInput = sealed(node, 'encryptedVerifierHashInput', key.salt.length);
  const verifierHash = sealed(node, 'encryptedVerifierHashValue', key.hashSize);
  const secret = sealed(node, 'encryptedKeyValue', keyData.keySize);
  const integrity = element(root, 'dataIntegrity') ?? broken();
  const hmacKey = sealed(integrity, 'encryptedHmacKey', keyData.hashSize);
  const hmacValue = sealed(integrity, 'encryptedHmacValue', keyData.hashSize);

  return async (password, data) => {
    const derive = await passwordKeys(key, password, spinCount, () => {
      budget.checkpoint();
      return true;
    });
    const iv = fit(key.salt, blockSize);
    const open = async (block: readonly number[], bytes: Bytes) =>
      cbcDecrypt(await derive(block), iv, bytes);
    const input = (await open(blocks.verifierInput, verifierInput)).slice(0, key.salt.length);
    const expected = (await open(blocks.verifierHash, verifierHash)).subarray(0, key.hashSize);
    if (!equal(await digest(key.hash, input), expected)) return null;
    const secretKey = await aesKey(
      (await open(blocks.secretKey, secret)).slice(0, keyData.keySize),
    );

    const unseal = async (block: readonly number[], bytes: Bytes) =>
      (await cbcDecrypt(secretKey, await vector(keyData, block), bytes)).slice(0, keyData.hashSize);
    const mac = await hmac(keyData.hash, await unseal(blocks.hmacKey, hmacKey), data);
    budget.checkpoint();
    if (!equal(mac, await unseal(blocks.hmacValue, hmacValue))) broken();

    const { size, blocks: encrypted } = packageSize(data);
    const plain = new Uint8Array(size);
    await segments(Math.ceil(encrypted.length / segmentSize), budget, async (i) => {
      const at = i * segmentSize;
      const segment = await cbcDecrypt(
        secretKey,
        await vector(keyData, counter(i)),
        encrypted.subarray(at, at + segmentSize),
      );
      plain.set(segment.subarray(0, size - at), at);
    });
    return plain;
  };
}

const random = (length: number) => crypto.getRandomValues(new Uint8Array(length));

/** AES-256 and SHA-512, as current Excel writes it. */
export async function writeAgile(data: Uint8Array, password: string, spinCount: number) {
  const settings = { hash: 'SHA-512', hashSize: 64, keySize: 32 };
  const keyData: Cipher = { ...settings, salt: random(16) };
  const key: Cipher = { ...settings, salt: random(16) };
  const secretBytes = random(32);
  const secretKey = await aesKey(secretBytes);

  const encrypted = new Uint8Array(8 + Math.ceil(data.length / blockSize) * blockSize);
  new DataView(encrypted.buffer).setBigUint64(0, BigInt(data.length), true);
  await segments(Math.ceil(data.length / segmentSize), undefined, async (i) => {
    const part = data.subarray(i * segmentSize, (i + 1) * segmentSize);
    const padded = new Uint8Array(Math.ceil(part.length / blockSize) * blockSize);
    padded.set(part);
    const block = await cbcEncrypt(secretKey, await vector(keyData, counter(i)), padded);
    encrypted.set(block, 8 + i * segmentSize);
  });

  const hmacKey = random(64);
  const mac = await hmac(keyData.hash, hmacKey, encrypted);
  const seal = async (block: readonly number[], bytes: Bytes) =>
    base64(await cbcEncrypt(secretKey, await vector(keyData, block), bytes));

  const derive = await passwordKeys(key, password, spinCount, () => true);
  const iv = key.salt;
  const lock = async (block: readonly number[], bytes: Bytes) =>
    base64(await cbcEncrypt(await derive(block), iv, bytes));
  const input = random(16);

  const attributes = ({ salt }: Cipher) =>
    `saltSize="${salt.length}" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" ` +
    `cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${base64(salt)}"`;
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    `<encryption xmlns="${namespace}" xmlns:p="${passwordEncryptor}">` +
    `<keyData ${attributes(keyData)}/>` +
    `<dataIntegrity encryptedHmacKey="${await seal(blocks.hmacKey, hmacKey)}" ` +
    `encryptedHmacValue="${await seal(blocks.hmacValue, mac)}"/>` +
    `<keyEncryptors><keyEncryptor uri="${passwordEncryptor}">` +
    `<p:encryptedKey spinCount="${spinCount}" ${attributes(key)} ` +
    `encryptedVerifierHashInput="${await lock(blocks.verifierInput, input)}" ` +
    `encryptedVerifierHashValue="${await lock(blocks.verifierHash, await digest(key.hash, input))}" ` +
    `encryptedKeyValue="${await lock(blocks.secretKey, secretBytes)}"/>` +
    '</keyEncryptor></keyEncryptors></encryption>';
  // Version 4.4 and the flag for Agile.
  const header = Uint8Array.of(4, 0, 4, 0, 0x40, 0, 0, 0);
  return { info: concat(header, new TextEncoder().encode(xml)), data: encrypted };
}
