// An encrypted Office document is a compound file around the encrypted package.
import { type Budget, invalid, XlsxReadError } from '../reader/budget.js';
import { readAgile, writeAgile } from './agile.js';
import { readCompound, writeCompound, type CompoundEntry } from './compound.js';
import type { Bytes, Unlock } from './primitives.js';
import { readStandard } from './standard.js';

// Excel encrypts some files with this password and opens them without asking.
const defaultPassword = 'VelvetSweatshop';

function scheme(info: Bytes, budget: Budget): Unlock {
  if (info.length < 8) invalid('ARCHIVE');
  const view = new DataView(info.buffer, info.byteOffset);
  const major = view.getUint16(0, true),
    minor = view.getUint16(2, true);
  if (major === 4 && minor === 4) return readAgile(info.subarray(8), budget);
  if (minor === 2 && major >= 2 && major <= 4) return readStandard(info, budget);
  return invalid('UNSUPPORTED');
}

const noWebCrypto = 'Encryption needs Web Crypto, which browsers offer only on HTTPS pages';

export async function decryptPackage(
  file: Uint8Array,
  password: string | undefined,
  budget: Budget,
): Promise<Uint8Array> {
  if (!globalThis.crypto?.subtle) throw new XlsxReadError('UNSUPPORTED', undefined, noWebCrypto);
  try {
    const container = readCompound(file, budget);
    if (!container.has('EncryptedPackage'))
      throw new XlsxReadError(
        'UNSUPPORTED',
        undefined,
        'Old binary .xls files and other compound files without an encrypted package are not supported',
      );
    const info = container.read('EncryptionInfo') as Bytes;
    const unlock = budget.run(() => scheme(info, budget));
    const data = container.read('EncryptedPackage') as Bytes;
    const plain = await unlock(password || defaultPassword, data);
    if (plain) return plain;
    throw password
      ? new XlsxReadError('PASSWORD', undefined, 'Wrong password')
      : new XlsxReadError('ENCRYPTED', undefined, 'The file is encrypted and needs a password');
  } catch (error) {
    if (error instanceof XlsxReadError) throw error;
    return invalid('ARCHIVE');
  }
}

// The data spaces of [MS-OFFCRYPTO] 2.1 say how the package is encrypted. They
// are the same in every file, and Excel expects them.
function words(...values: number[]): number[] {
  return values.flatMap((value) => [0, 8, 16, 24].map((bit) => (value >>> bit) & 255));
}
// A length, UTF-16LE text and padding to four bytes.
function text(value: string): number[] {
  const bytes = [...value].flatMap((char) => [char.charCodeAt(0), 0]);
  return [...words(bytes.length), ...bytes, ...(value.length % 2 ? [0, 0] : [])];
}
const version = [1, 0, 0, 0];
const space = 'StrongEncryptionDataSpace';
const transform = 'StrongEncryptionTransform';
function dataSpaces(): CompoundEntry {
  const stream = (name: string, bytes: number[]) => ({ name, data: Uint8Array.from(bytes) });
  const storage = (name: string, ...children: CompoundEntry[]) => ({ name, children });
  const reference = [...words(1, 0), ...text('EncryptedPackage'), ...text(space)];
  const identity = [...words(1), ...text('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}')];
  return storage(
    '\u0006DataSpaces',
    stream('Version', [
      ...text('Microsoft.Container.DataSpaces'),
      ...version,
      ...version,
      ...version,
    ]),
    stream('DataSpaceMap', [...words(8, 1, reference.length + 4), ...reference]),
    storage('DataSpaceInfo', stream(space, [...words(8, 1), ...text(transform)])),
    storage(
      'TransformInfo',
      storage(
        transform,
        stream('\u0006Primary', [
          ...words(identity.length + 4),
          ...identity,
          ...text('Microsoft.Container.EncryptionTransform'),
          ...version,
          ...version,
          ...version,
          // No name, block size or mode here, and the reserved value 4.
          ...words(0, 0, 0, 4),
        ]),
      ),
    ),
  );
}

/** Only tests pass a spin count other than that of Excel. */
export async function encryptPackage(
  data: Uint8Array,
  password: string,
  spinCount = 100000,
): Promise<Uint8Array> {
  if (!globalThis.crypto?.subtle) throw new Error(noWebCrypto);
  const { info, data: encrypted } = await writeAgile(data, password, spinCount);
  return writeCompound([
    dataSpaces(),
    { name: 'EncryptionInfo', data: info },
    { name: 'EncryptedPackage', data: encrypted },
  ]);
}
