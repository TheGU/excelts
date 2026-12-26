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

export interface WorkbookProtectionOptions {
  /** Block adding, deleting, renaming, moving and hiding sheets. Defaults to true. */
  lockStructure?: boolean;
  /** Keep the size and position of the workbook window. Defaults to false. */
  lockWindows?: boolean;
  spinCount?: number;
}
const locks = ['lockStructure', 'lockWindows', 'lockRevision'] as const;
export const verifierOwners = ['workbook', 'revisions'] as const;
/** The attributes of workbookProtection in a file. */
export interface WorkbookProtection {
  readonly lockStructure?: boolean;
  readonly lockWindows?: boolean;
  readonly lockRevision?: boolean;
  readonly workbookAlgorithmName?: string;
  readonly workbookHashValue?: string;
  readonly workbookSaltValue?: string;
  readonly workbookSpinCount?: number;
  /** Legacy OOXML password verifier, represented as hex. */
  readonly workbookPassword?: string;
  readonly revisionsAlgorithmName?: string;
  readonly revisionsHashValue?: string;
  readonly revisionsSaltValue?: string;
  readonly revisionsSpinCount?: number;
  readonly revisionsPassword?: string;
}

export function checkedSpins(value: number): number {
  if (!Number.isSafeInteger(value) || value < 0 || value > 10000000)
    throw new RangeError('Invalid protection spin count');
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

type Hash = { algorithmName: string; saltValue: string; hashValue: string };
// The verifier of the OOXML standard. Resolves to null once nothing waits for it.
async function hashPassword(
  password: string,
  spinCount: number,
  current: () => boolean,
): Promise<Hash | null> {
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
  return {
    algorithmName: 'SHA-512',
    saltValue: base64(salt),
    hashValue: base64(new Uint8Array(hash)),
  };
}

/** Excel's worksheet verifier is for editing restrictions. It provides no file encryption. */
export async function protectSheet(
  password: string,
  options: Partial<WorksheetProtection>,
  current: () => boolean,
): Promise<SheetProtection | null> {
  const { spinCount = 100000, ...settings } = options;
  if (!password) return Object.freeze({ sheet: true, ...settings });
  const hash = await hashPassword(password, spinCount, current);
  return hash && Object.freeze({ sheet: true, ...settings, ...hash, spinCount });
}

export function workbookSettings(
  input: WorkbookProtectionOptions | null,
): Required<Omit<WorkbookProtectionOptions, 'spinCount'>> & { spinCount: number } {
  const options = input ?? {};
  const lockStructure = looseFlag(options.lockStructure) ?? true;
  const lockWindows = looseFlag(options.lockWindows) ?? false;
  if (typeof lockStructure !== 'boolean' || typeof lockWindows !== 'boolean')
    throw new TypeError('Invalid protection flag');
  const spinCount = looseNumber(options.spinCount);
  return {
    lockStructure,
    lockWindows,
    spinCount: spinCount === undefined ? 100000 : requestedSpins(spinCount),
  };
}

export async function protectBook(
  password: string,
  { spinCount, ...settings }: ReturnType<typeof workbookSettings>,
  current: () => boolean,
): Promise<WorkbookProtection | null> {
  if (!password) return Object.freeze(settings);
  const hash = await hashPassword(password, spinCount, current);
  return (
    hash &&
    Object.freeze({
      ...settings,
      workbookAlgorithmName: hash.algorithmName,
      workbookSaltValue: hash.saltValue,
      workbookHashValue: hash.hashValue,
      workbookSpinCount: spinCount,
    })
  );
}

/** A protection record and the password hash that may still replace it. */
export class ProtectionState<T> {
  #value: T | null = null;
  #version = 0;
  #pending: { work: Promise<T | null>; held: boolean } | undefined;
  get value(): T | null {
    return this.#value;
  }
  /** Replace the record and cancel pending work. */
  set value(next: T | null) {
    this.#version++;
    this.#pending = undefined;
    this.#value = next;
  }
  async request(hash: (current: () => boolean) => Promise<T | null>): Promise<void> {
    const version = ++this.#version;
    const request = { held: false };
    // A writer waiting for this hash still needs it after a later request.
    const current = () => request.held || this.#version === version;
    const work = hash(current).then((next) => {
      if (this.#version === version) this.#value = next;
      return next;
    });
    this.#pending = Object.assign(request, { work });
    try {
      await work;
    } finally {
      if (this.#pending === request) this.#pending = undefined;
    }
  }
  /** The newest password hash while WebCrypto is still computing it.
   * ExcelJS hashes synchronously, so writers wait for this before encoding. */
  hold(): Promise<T | null> | undefined {
    if (this.#pending) this.#pending.held = true;
    return this.#pending?.work;
  }
}

function checkVerifier(
  kind: 'worksheet' | 'workbook',
  { algorithmName, hashValue, saltValue, password }: Record<string, string | undefined>,
  spinCount: number | undefined,
): void {
  if (password !== undefined && !/^[a-f0-9]{1,4}$/i.test(password))
    throw new RangeError(`Invalid ${kind} verifier`);
  if (algorithmName === undefined && saltValue === undefined && hashValue === undefined) return;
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
    throw new RangeError(`Invalid ${kind} verifier`);
}

/** Check a record from a model or an assignment before it reaches a file. */
export function checkedProtection(value: SheetProtection): SheetProtection {
  const { sheet, algorithmName, hashValue, saltValue, password, spinCount } = value;
  if (typeof sheet !== 'boolean') throw new TypeError('Invalid protection flag');
  const settings = protectionSettings(value);
  checkVerifier('worksheet', { algorithmName, hashValue, saltValue, password }, spinCount);
  return Object.freeze({ ...value, ...settings });
}

export function checkedWorkbookProtection(input: WorkbookProtection): WorkbookProtection {
  if (typeof input !== 'object') throw new TypeError('Expected a workbook protection record');
  const result: { -readonly [K in keyof WorkbookProtection]: WorkbookProtection[K] } = {};
  for (const key of locks) {
    const value = looseFlag(input[key]);
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError('Invalid protection flag');
    result[key] = value;
  }
  for (const owner of verifierOwners) {
    const spins = looseNumber(input[`${owner}SpinCount`]);
    if (spins !== undefined) result[`${owner}SpinCount`] = checkedSpins(spins);
    const fields: Record<string, string | undefined> = {};
    const names = [
      ['algorithmName', `${owner}AlgorithmName`],
      ['hashValue', `${owner}HashValue`],
      ['saltValue', `${owner}SaltValue`],
      ['password', `${owner}Password`],
    ] as const;
    for (const [field, key] of names) {
      const value = input[key] ?? undefined;
      if (value === undefined) continue;
      if (typeof value !== 'string') throw new TypeError('Invalid workbook verifier');
      fields[field] = result[key] = value;
    }
    checkVerifier('workbook', fields, spins);
  }
  return Object.freeze(result);
}
