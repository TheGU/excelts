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
// The verifier is inert text here. Excel checks it only when a user unlocks the sheet.
export function readProtection({ attrs }: XmlNode): SheetProtection {
  const flag = (value: string | undefined) => value === '1' || value === 'true';
  const settings: Partial<WorksheetProtection> = {};
  for (const key of permissions) if (attrs[key] !== undefined) settings[key] = !flag(attrs[key]);
  const spinCount = optional(() => checkedSpins(Number(attrs.spinCount)));
  const { algorithmName, saltValue, hashValue, password } = attrs;
  return Object.freeze({
    sheet: flag(attrs.sheet),
    ...settings,
    ...(password !== undefined && { password }),
    ...(algorithmName !== undefined && { algorithmName }),
    ...(hashValue !== undefined && { hashValue }),
    ...(saltValue !== undefined && { saltValue }),
    ...(spinCount !== undefined && { spinCount }),
  });
}
