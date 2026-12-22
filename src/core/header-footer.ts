import { checkText } from './value.js';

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
    const value = input[key];
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError(`Invalid ${key}`);
    result[key] = value;
  }
  for (const key of headerFields) {
    const value = input[key];
    if (value === undefined) continue;
    if (value !== null) checkText(value);
    result[key] = value;
  }
  return result;
}
