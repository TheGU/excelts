import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import type { ColumnDefinition } from './column.js';
import { defaultCellLimit } from './limits.js';
import { Range } from './range.js';

/** A header above several columns. Width, key and style belong to the children. */
export interface ColumnGroup {
  readonly header: string;
  readonly children: readonly (ColumnDefinition | ColumnGroup)[];
  readonly key?: never;
  readonly width?: never;
  readonly style?: never;
  readonly hidden?: never;
  readonly outlineLevel?: never;
}

export interface ColumnLayout {
  /** One definition for each worksheet column. */
  leaves: readonly ColumnDefinition[];
  /** The group headers above each column, from the top. Absent without groups. */
  groups?: string[][];
  /** The cells that the group headers cover. */
  spans: Range[];
}

interface Group {
  header: string;
  parent: Group | undefined;
  level: number;
}
interface Frame {
  source: object | undefined;
  items: readonly (ColumnDefinition | ColumnGroup)[];
  next: number;
  group: Group | undefined;
  first: number;
}

function isGroup(
  definition: ColumnDefinition | ColumnGroup | undefined,
): definition is ColumnGroup {
  const children = (definition as { children?: unknown } | null | undefined)?.children;
  // The leaves of a tree table can have an empty list. ExcelJS does not look at it.
  return children != null && !(Array.isArray(children) && !children.length);
}

// Levels times columns bounds both the header paths and the cells to write.
export function checkHeaderSize(rows: number, columns: number): void {
  if (rows > MAX_ROWS || rows * columns > defaultCellLimit)
    throw new RangeError('Too many header cells');
}

/** Walk the groups without recursion, since input can be arbitrarily deep. */
export function columnLayout(
  definitions: readonly (ColumnDefinition | ColumnGroup)[],
): ColumnLayout {
  if (definitions.length > MAX_COLUMNS) throw new RangeError('Too many columns');
  const items = Array.from(definitions);
  if (!items.some(isGroup))
    return { leaves: definitions as readonly ColumnDefinition[], spans: [] };
  const leaves: ColumnDefinition[] = [];
  const parents: (Group | undefined)[] = [];
  const spans: Range[] = [];
  const open = new Set<object>();
  const stack: Frame[] = [{ source: undefined, items, next: 0, group: undefined, first: 0 }];
  let levels = 0;
  while (stack.length) {
    const frame = stack.at(-1)!;
    const { group } = frame;
    if (frame.next === frame.items.length) {
      stack.pop();
      if (!group) continue;
      open.delete(frame.source!);
      if (leaves.length - frame.first > 1)
        spans.push(new Range(group.level, frame.first + 1, group.level, leaves.length));
      continue;
    }
    const item = frame.items[frame.next++];
    // Only the top list may have holes, as without groups.
    if (group && (!item || typeof item !== 'object'))
      throw new TypeError('A column group holds column definitions or groups');
    if (!isGroup(item)) {
      if (leaves.length === MAX_COLUMNS) throw new RangeError('Too many columns');
      leaves.push(item as ColumnDefinition);
      parents.push(group);
      checkHeaderSize(levels, leaves.length);
      continue;
    }
    const { header, children } = item;
    if (typeof header !== 'string') throw new TypeError('A column group needs a header string');
    for (const key of ['key', 'width', 'style', 'hidden', 'outlineLevel'] as const)
      if (item[key] != null)
        throw new TypeError(`A column group has no ${key}. It belongs to the child columns`);
    if (!Array.isArray(children)) throw new TypeError('Expected a list of child columns');
    if (open.has(item)) throw new TypeError('A column group cannot contain itself');
    open.add(item);
    const level = (group?.level ?? 0) + 1;
    levels = Math.max(levels, level);
    checkHeaderSize(levels, leaves.length);
    stack.push({
      source: item,
      items: children,
      next: 0,
      group: { header, parent: group, level },
      first: leaves.length,
    });
  }
  const groups = parents.map((parent) => {
    const path: string[] = [];
    for (let group = parent; group; group = group.parent) path.push(group.header);
    return path.reverse();
  });
  return { leaves, groups, spans };
}
