import { checkColumn } from './address.js';
import { Column } from './column.js';
import type { StyleValidation } from './field-editor.js';
import type { Worksheet } from './worksheet.js';

// Handles and explicit aliases belong to positions. A declaration travels
// with its column metadata. Stage both before any live coordinate changes.
export function prepareColumnSplice(
  sheet: Worksheet,
  current: readonly Column[],
  bindings: Map<string, number>,
  start: number,
  remove: number,
  insert: number,
  styles: StyleValidation,
) {
  const delta = insert - remove;
  const columns = current.slice();
  const first = start + insert;
  const last = current.length + Math.max(0, delta);
  const extent = insert ? Math.max(first - 1, last) : last;
  if (extent) checkColumn(extent);
  while (columns.length < extent) columns.push(new Column(sheet, columns.length + 1));

  const keys = new Map(bindings);
  const changes: (() => void)[] = [];
  function move(to: number) {
    const target = columns[to - 1]!;
    const source = current[to - delta - 1];
    const previous = target.key;
    if (previous !== undefined && keys.get(previous) === to) keys.delete(previous);
    if (source?.key !== undefined) keys.set(source.key, to);
    changes.push(target.prepareShift(source, styles));
  }

  // Register a moved key before clearing its former slot. This preserves
  // its order and prevents a later move from deleting the new binding.
  if (delta > 0) for (let n = last; n >= first; n--) move(n);
  if (delta < 0) for (let n = first; n <= last; n++) move(n);

  return {
    columns,
    publish() {
      for (const apply of changes) apply();
      for (let n = start; n < first && n <= current.length; n++) columns[n - 1]!.defn = null;
      // Rows share this map, including rows created before the splice.
      bindings.clear();
      for (const [key, column] of keys) bindings.set(key, column);
    },
  };
}
