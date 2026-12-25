import { checkContent } from './value.js';
import { looseFlag } from './loose.js';

export interface HeaderFooter {
  differentFirst?: boolean;
  differentOddEven?: boolean;
  firstHeader?: string | null;
  firstFooter?: string | null;
  evenHeader?: string | null;
  evenFooter?: string | null;
  oddHeader?: string | null;
  oddFooter?: string | null;
}

export const headerFlags = ['differentFirst', 'differentOddEven'] as const;
export const headerFields = [
  'oddHeader',
  'oddFooter',
  'evenHeader',
  'evenFooter',
  'firstHeader',
  'firstFooter',
] as const;

// Read only supported fields. A shared input may still be edited by another
// worksheet after this model, document or streaming sheet is captured.
export function captureHeaderFooter(input: HeaderFooter): HeaderFooter {
  const result: HeaderFooter = {};
  for (const key of headerFlags) {
    const value = looseFlag(input[key]);
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError(`Invalid ${key}`);
    result[key] = value;
  }
  for (const key of headerFields) {
    const value = input[key];
    // ExcelJS writes only strings here.
    if (value === undefined || typeof value === 'number' || typeof value === 'boolean') continue;
    if (value !== null) checkContent(value);
    result[key] = value;
  }
  return result;
}
