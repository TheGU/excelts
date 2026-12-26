import {
  checkedIgnoredError,
  ignoredAreas,
  ignoredErrorFlags,
  type IgnoredError,
} from '../core/ignored-errors.js';
import { flag } from './xf.js';
import { optional, type Budget } from './reader/budget.js';
import { children, type XmlNode } from './reader/node.js';

export function ignoredErrorsXml(records: readonly IgnoredError[]): string {
  if (!records.length) return '';
  const entries = records.map((record) => {
    // Records stay editable, so check them again.
    const checked = checkedIgnoredError(record);
    const ref = ignoredAreas(checked.ref)
      .map((area) => area.shortRange)
      .join(' ');
    const attrs = ignoredErrorFlags.map((key) => (checked[key] ? ` ${key}="1"` : ''));
    return `<ignoredError sqref="${ref}"${attrs.join('')}/>`;
  });
  return `<ignoredErrors>${entries.join('')}</ignoredErrors>`;
}

export function readIgnoredErrors(node: XmlNode, budget: Budget): IgnoredError[] {
  return children(node, 'ignoredError').flatMap(({ attrs }) => {
    const ref = attrs.sqref ?? '';
    // Each record counts at least once.
    budget.take('maxIgnoredErrors', ref.trim().split(/\s+/).length);
    const record: IgnoredError = { ref };
    for (const key of ignoredErrorFlags) {
      const value = flag(attrs[key]);
      if (value !== undefined) record[key] = value;
    }
    return optional(() => checkedIgnoredError(record)) ?? [];
  });
}
