import { invalid } from './budget.js';

// Source is the part that owns the relationship. The root package uses an empty source.
export function resolveTarget(source: string, target: string): string {
  if (!target || /[\\?#:\p{Cc}]|%(?:2f|5c|2e)/iu.test(target)) invalid('PACKAGE');
  const parts = target.startsWith('/') ? [] : source.split('/').slice(0, -1);
  if (target.startsWith('/')) target = target.slice(1);
  for (const segment of target.split('/')) {
    if (!segment || segment === '.') invalid('PACKAGE');
    if (segment === '..') {
      if (!parts.length) invalid('PACKAGE');
      parts.pop();
    } else parts.push(segment);
  }
  if (!parts.length) invalid('PACKAGE');
  return parts.join('/');
}

export function relsPath(source: string): string {
  if (!source) return '_rels/.rels';
  if (resolveTarget('', source) !== source) invalid('PACKAGE');
  const split = source.lastIndexOf('/') + 1;
  return source.slice(0, split) + '_rels/' + source.slice(split) + '.rels';
}
