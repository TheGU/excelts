import {
  permissions,
  checkedSpins,
  type SheetProtection,
  type WorksheetProtection,
} from '../core/protection.js';
import { escapeAttribute } from './xml.js';
import { invalid } from './reader/budget.js';
import type { XmlNode } from './reader/node.js';

export function protectionXml(model: SheetProtection | null): string {
  if (!model) return '';
  const attrs = [`sheet="${+model.sheet}"`];
  for (const key of permissions) {
    const allowed = model[key];
    if (allowed !== undefined) attrs.push(`${key}="${Number(!allowed)}"`);
  }
  for (const key of ['algorithmName', 'saltValue', 'hashValue', 'spinCount', 'password'] as const) {
    const value = model[key];
    if (value !== undefined) attrs.push(`${key}="${escapeAttribute(String(value))}"`);
  }
  return `<sheetProtection ${attrs.join(' ')}/>`;
}
function flag(value: string): boolean {
  if (value === 'true' || value === '1') return true;
  if (value === 'false' || value === '0') return false;
  return invalid();
}
function binary(value: string): number {
  if (!value || value.length > 1024 || !/^[A-Za-z0-9+/]+={0,2}$/.test(value)) return invalid();
  const bytes = atob(value);
  if (btoa(bytes) !== value) invalid();
  return bytes.length;
}
export function readProtection(node: XmlNode): SheetProtection {
  const { sheet, algorithmName, saltValue, hashValue, spinCount, password } = node.attrs;
  if (node.children.length) invalid('UNSUPPORTED');
  const settings: Partial<WorksheetProtection> = {};
  for (const key of permissions) {
    const value = node.attrs[key];
    if (value !== undefined) settings[key] = !flag(value);
  }
  const base = { sheet: flag(sheet ?? '0'), ...settings };
  if (password !== undefined && !/^[a-f0-9]{1,4}$/i.test(password)) invalid();
  if ([algorithmName, saltValue, hashValue, spinCount].every((item) => item === undefined))
    return Object.freeze({ ...base, ...(password !== undefined && { password }) });
  if (
    password !== undefined ||
    !algorithmName ||
    !saltValue ||
    !hashValue ||
    !spinCount ||
    !/^\d+$/.test(spinCount)
  )
    invalid();
  const lengths = new Map([
    ['SHA-1', 20],
    ['SHA-256', 32],
    ['SHA-384', 48],
    ['SHA-512', 64],
  ]);
  const length = lengths.get(algorithmName.toUpperCase());
  if (!length) invalid('UNSUPPORTED');
  if (binary(hashValue) !== length || !binary(saltValue)) invalid();
  return Object.freeze({
    ...base,
    algorithmName,
    hashValue,
    saltValue,
    spinCount: checkedSpins(Number(spinCount)),
  });
}
