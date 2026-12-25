import {
  permissions,
  checkedSpins,
  type SheetProtection,
  type WorksheetProtection,
} from '../core/protection.js';
import { escapeAttribute } from './xml.js';
import { optional } from './reader/budget.js';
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
const digestSizes = new Map([
  ['SHA-1', 20],
  ['SHA-256', 32],
  ['SHA-384', 48],
  ['SHA-512', 64],
]);

// Keep only a verifier that a workbook model accepts again.
function readVerifier({ algorithmName, hashValue, saltValue, password }: XmlNode['attrs']) {
  const legacy =
    password !== undefined && /^[a-f0-9]{1,4}$/i.test(password) ? { password } : undefined;
  const size = digestSizes.get(algorithmName?.toUpperCase() ?? '');
  const modern = optional(() =>
    size &&
    hashValue &&
    saltValue &&
    hashValue.length <= 1024 &&
    saltValue.length <= 1024 &&
    atob(hashValue).length === size &&
    atob(saltValue).length
      ? { algorithmName: algorithmName!, hashValue, saltValue }
      : undefined,
  );
  return { legacy, modern };
}

// The verifier is inert text here. Excel checks it only when a user unlocks the sheet.
export function readProtection({ attrs }: XmlNode): SheetProtection {
  const flag = (value: string | undefined) => value === '1' || value === 'true';
  const settings: Partial<WorksheetProtection> = {};
  for (const key of permissions) if (attrs[key] !== undefined) settings[key] = !flag(attrs[key]);
  const spinCount = optional(() => checkedSpins(Number(attrs.spinCount)));
  const { legacy, modern } = readVerifier(attrs);
  return Object.freeze({
    sheet: flag(attrs.sheet),
    ...settings,
    // A model holds one kind of verifier. The salted hash needs its spin count.
    ...(modern && spinCount !== undefined ? modern : legacy),
    ...(spinCount !== undefined && { spinCount }),
  });
}
