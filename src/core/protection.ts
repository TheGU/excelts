import { looseFlag, looseNumber } from './loose.js';
export const permissions = [
  'objects',
  'scenarios',
  'selectLockedCells',
  'selectUnlockedCells',
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertColumns',
  'insertRows',
  'insertHyperlinks',
  'deleteColumns',
  'deleteRows',
  'sort',
  'autoFilter',
  'pivotTables',
] as const;
type Permission = (typeof permissions)[number];
export interface WorksheetProtection extends Record<Permission, boolean> {
  spinCount: number;
}
export interface SheetProtection extends Readonly<Partial<WorksheetProtection>> {
  readonly sheet: boolean;
  readonly algorithmName?: string;
  readonly saltValue?: string;
  readonly hashValue?: string;
  /** Legacy OOXML password verifier, represented as hex. */
  readonly password?: string;
}

export function checkedSpins(value: number): number {
  if (!Number.isSafeInteger(value) || value < 0 || value > 10000000)
    throw new RangeError('Invalid worksheet protection spin count');
  return value;
}

// ExcelJS rounds the spin count of a request and replaces a non-finite one.
export function requestedSpins(value: number): number {
  return checkedSpins(Number.isFinite(value) ? Math.round(Math.max(0, value)) : 100000);
}

export function protectionSettings(
  input: Partial<WorksheetProtection> | null,
  spins: (value: number) => number = checkedSpins,
): Partial<WorksheetProtection> & { sheet?: boolean } {
  const options: Partial<WorksheetProtection> & { sheet?: unknown } = input ?? {};
  const result: Partial<WorksheetProtection> & { sheet?: boolean } = {};
  // ExcelJS lets an option, outside its types, leave the sheet unprotected.
  const sheet = looseFlag(options.sheet);
  if (sheet !== undefined) {
    if (typeof sheet !== 'boolean') throw new TypeError('Invalid protection flag');
    result.sheet = sheet;
  }
  for (const key of permissions) {
    const value = looseFlag(options[key]);
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError('Invalid worksheet permission');
    result[key] = value;
  }
  const spinCount = looseNumber(options.spinCount);
  if (spinCount !== undefined) result.spinCount = spins(spinCount);
  return result;
}

function base64(bytes: Uint8Array): string {
  return btoa(String.fromCharCode(...bytes));
}

/** Excel's worksheet verifier is for editing restrictions. It provides no file encryption. */
export async function protectSheet(
  password: string,
  options: Partial<WorksheetProtection>,
  current: () => boolean,
): Promise<SheetProtection | null> {
  const { spinCount = 100000, ...settings } = options;
  if (!password) return Object.freeze({ sheet: true, ...settings });
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const initial = new Uint8Array(salt.length + password.length * 2);
  initial.set(salt);
  const chars = new DataView(initial.buffer, salt.length);
  for (let i = 0; i < password.length; i++) chars.setUint16(2 * i, password.charCodeAt(i), true);
  let hash = await crypto.subtle.digest('SHA-512', initial);
  initial.fill(0);
  const block = new Uint8Array(68);
  const counter = new DataView(block.buffer, 64);
  for (let i = 0; i < spinCount; i++) {
    if (!current()) return null;
    block.set(new Uint8Array(hash));
    counter.setUint32(0, i, true);
    hash = await crypto.subtle.digest('SHA-512', block);
  }
  return Object.freeze({
    sheet: true,
    ...settings,
    algorithmName: 'SHA-512',
    saltValue: base64(salt),
    hashValue: base64(new Uint8Array(hash)),
    spinCount,
  });
}

/** Check a record from a model or an assignment before it reaches a file. */
export function checkedProtection(value: SheetProtection): SheetProtection {
  const { sheet, algorithmName, hashValue, saltValue, password, spinCount } = value;
  if (typeof sheet !== 'boolean') throw new TypeError('Invalid protection flag');
  const settings = protectionSettings(value);
  if (password !== undefined && !/^[a-f0-9]{1,4}$/i.test(password))
    throw new RangeError('Invalid worksheet verifier');
  if (algorithmName !== undefined || saltValue !== undefined || hashValue !== undefined) {
    const size = new Map([
      ['SHA-1', 20],
      ['SHA-256', 32],
      ['SHA-384', 48],
      ['SHA-512', 64],
    ]).get(algorithmName?.toUpperCase() ?? '');
    if (
      password !== undefined ||
      !size ||
      !hashValue ||
      !saltValue ||
      spinCount === undefined ||
      hashValue.length > 1024 ||
      saltValue.length > 1024 ||
      atob(hashValue).length !== size ||
      !atob(saltValue).length
    )
      throw new RangeError('Invalid worksheet verifier');
  }
  return Object.freeze({ ...value, ...settings });
}
