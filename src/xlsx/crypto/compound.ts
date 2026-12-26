// The compound file container of [MS-CFB]. Only the root level is read.
import { type Budget, invalid } from '../reader/budget.js';
import { isCompound, signature } from './signature.js';

const difatSector = 0xfffffffc;
const fatSector = 0xfffffffd;
const endOfChain = 0xfffffffe;
const none = 0xffffffff;
const miniSize = 64;
// Shorter streams live inside the stream of the root entry.
const miniCutoff = 4096;
const entrySize = 128;
const headerFat = 109;

interface Found {
  type: number;
  start: number;
  size: number;
}

/** The streams below the root. A stream is copied only when it is asked for. */
export function readCompound(file: Uint8Array, budget: Budget) {
  const broken = (): never => invalid('ARCHIVE');
  const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  if (file.length < 512 || !isCompound(file)) broken();
  const major = u16(26);
  const shift = u16(30);
  if (
    u16(28) !== 0xfffe ||
    !((major === 3 && shift === 9) || (major === 4 && shift === 12)) ||
    u16(32) !== 6 ||
    u32(56) !== miniCutoff
  )
    broken();
  const sectorSize = 1 << shift;
  const perSector = sectorSize / 4;
  // The header takes the first sector.
  const sectors = Math.max(0, Math.ceil(file.length / sectorSize) - 1);
  // Every part must be complete up to the length that is used.
  function offset(sector: number, length = sectorSize): number {
    const at = (sector + 1) * sectorSize;
    if (sector >= sectors || at + length > file.length) broken();
    return at;
  }

  // The sectors that hold the allocation table, listed in the header and in a chain.
  const fatCount = u32(44);
  if (fatCount > sectors) broken();
  const fat: number[] = [];
  for (let i = 0; i < Math.min(fatCount, headerFat); i++) fat.push(u32(76 + 4 * i));
  // Each step adds entries, so the count ends the walk.
  for (let next = u32(68); fat.length < fatCount;) {
    budget.checkpoint();
    const at = offset(next);
    for (let i = 0; i < perSector - 1 && fat.length < fatCount; i++) fat.push(u32(at + 4 * i));
    next = u32(at + sectorSize - 4);
  }
  function following(sector: number): number {
    const table = fat[Math.floor(sector / perSector)];
    if (table === undefined) return broken();
    return u32(offset(table) + 4 * (sector % perSector));
  }
  /** The sectors of a chain, all of it or at least `count`. A sector that
   * returns ends it as broken. */
  function chain(start: number, next: (sector: number) => number, limit: number, count?: number) {
    const list: number[] = [];
    const seen = new Set<number>();
    for (let sector = start; count === undefined ? sector !== endOfChain : list.length < count;) {
      if (sector >= limit || seen.has(sector)) broken();
      if (list.length % 1024 === 0) budget.checkpoint();
      seen.add(sector);
      list.push(sector);
      sector = next(sector);
    }
    return list;
  }
  function copy(list: readonly number[], size: number, unit: number, at: (id: number) => number) {
    const bytes = new Uint8Array(size);
    for (const [i, id] of list.entries()) {
      const from = at(id);
      bytes.set(file.subarray(from, from + Math.min(unit, size - i * unit)), i * unit);
    }
    return bytes;
  }
  function stored(start: number, size: number): Uint8Array {
    if (size > file.length) broken();
    const list = chain(start, following, sectors, Math.ceil(size / sectorSize));
    return copy(list, size, sectorSize, (id) => {
      const last = id === list.at(-1) ? size % sectorSize || sectorSize : sectorSize;
      return offset(id, last);
    });
  }

  const directory = chain(u32(48), following, sectors);
  const perDirectory = sectorSize / entrySize;
  const entries = directory.length * perDirectory;
  function record(id: number): number {
    const sector = directory[Math.floor(id / perDirectory)];
    if (sector === undefined) return broken();
    return offset(sector) + entrySize * (id % perDirectory);
  }
  function entry(at: number): Found {
    // Version 3 leaves the high half of a size undefined.
    const high = major === 3 ? 0 : u32(at + 124);
    if (high) broken();
    return { type: file[at + 66]!, start: u32(at + 116), size: u32(at + 120) };
  }
  if (!entries) broken();
  const rootAt = record(0);
  const root = entry(rootAt);
  if (root.type !== 5) broken();

  // The names of one level form a binary tree. Walk it without recursion.
  const found = new Map<string, Found>();
  const visited = new Set<number>([0]);
  const pending = [u32(rootAt + 76)];
  while (pending.length) {
    const id = pending.pop()!;
    if (id === none) continue;
    if (id >= entries || visited.has(id)) broken();
    visited.add(id);
    budget.check('maxEntries', visited.size);
    budget.checkpoint();
    const at = record(id);
    const length = u16(at + 64);
    if (length < 2 || length > 64 || length % 2) broken();
    let name = '';
    for (let i = 0; i < length - 2; i += 2) name += String.fromCharCode(u16(at + i));
    // Names differ by more than their case.
    const key = name.toUpperCase();
    if (found.has(key)) broken();
    found.set(key, entry(at));
    pending.push(u32(at + 68), u32(at + 72));
  }

  function short(start: number, size: number): Uint8Array {
    if (root.size > file.length) broken();
    const container = chain(root.start, following, sectors, Math.ceil(root.size / sectorSize));
    const tableCount = u32(64);
    if (tableCount > sectors) broken();
    const table = chain(u32(60), following, sectors, tableCount);
    const next = (mini: number) => {
      const sector = table[Math.floor(mini / perSector)];
      if (sector === undefined) return broken();
      return u32(offset(sector) + 4 * (mini % perSector));
    };
    const count = Math.ceil(size / miniSize);
    const list = chain(start, next, Math.ceil(root.size / miniSize), count);
    return copy(list, size, miniSize, (mini) => {
      const sector = container[Math.floor((mini * miniSize) / sectorSize)]!;
      const within = (mini * miniSize) % sectorSize;
      return offset(sector, within + miniSize) + within;
    });
  }

  const stream = (name: string) => {
    const item = found.get(name.toUpperCase());
    return item?.type === 2 ? item : undefined;
  };
  return {
    has: (name: string) => !!stream(name),
    read(name: string): Uint8Array {
      const item = stream(name) ?? broken();
      return item.size < miniCutoff ? short(item.start, item.size) : stored(item.start, item.size);
    },
  };
}

export interface CompoundEntry {
  name: string;
  /** A stream has data and a storage has children. */
  data?: Uint8Array;
  children?: readonly CompoundEntry[];
}

interface Written {
  name: string;
  type: number;
  data: Uint8Array | undefined;
  left: number;
  right: number;
  child: number;
  red: boolean;
  start: number;
  size: number;
}

// Shorter names come first. Names of one length compare in upper case.
function order(a: CompoundEntry, b: CompoundEntry): number {
  const x = a.name.toUpperCase(),
    y = b.name.toUpperCase();
  return x.length - y.length || (x < y ? -1 : x > y ? 1 : 0);
}

// A balanced red-black tree: only an incomplete lowest level is red.
function directoryEntries(top: readonly CompoundEntry[]): Written[] {
  const blank = { left: none, right: none, child: none, red: false, start: 0, size: 0 };
  const list: Written[] = [{ ...blank, name: 'Root Entry', type: 5, data: undefined }];
  function level(children: readonly CompoundEntry[]): number {
    const sorted = [...children].sort(order);
    const depth = Math.floor(Math.log2(sorted.length));
    const complete = sorted.length === 2 ** (depth + 1) - 1;
    function tree(from: number, to: number, at: number): number {
      if (from >= to) return none;
      const middle = (from + to) >> 1;
      const { name, data, children: below } = sorted[middle]!;
      const item = { ...blank, name, type: data ? 2 : 1, data, size: data?.length ?? 0 };
      const id = list.push(item) - 1;
      item.red = at === depth && !complete;
      item.left = tree(from, middle, at + 1);
      item.right = tree(middle + 1, to, at + 1);
      if (below?.length) item.child = level(below);
      return id;
    }
    return tree(0, sorted.length, 0);
  }
  list[0]!.child = level(top);
  return list;
}

/** A version 3 file with sectors of 512 bytes, as Excel writes it. */
export function writeCompound(top: readonly CompoundEntry[]): Uint8Array {
  const sectorSize = 512;
  const perSector = sectorSize / 4;
  const list = directoryEntries(top);
  const short = list.filter((item) => item.data && item.size < miniCutoff);
  const long = list.filter((item) => item.data && item.size >= miniCutoff);
  let miniSectors = 0;
  for (const item of short) {
    item.start = item.size ? miniSectors : endOfChain;
    miniSectors += Math.ceil(item.size / miniSize);
  }
  const directorySectors = Math.ceil(list.length / (sectorSize / entrySize));
  const miniTableSectors = Math.ceil(miniSectors / perSector);
  const miniStreamSectors = Math.ceil((miniSectors * miniSize) / sectorSize);
  const dataSectors =
    directorySectors +
    miniTableSectors +
    miniStreamSectors +
    long.reduce((sum, item) => sum + Math.ceil(item.size / sectorSize), 0);
  // The allocation table also covers itself and the sectors that list it.
  let fatCount = 0,
    difatCount = 0;
  for (;;) {
    const needed = Math.ceil((dataSectors + fatCount + difatCount) / perSector);
    const listed = Math.ceil(Math.max(0, needed - headerFat) / (perSector - 1));
    if (needed === fatCount && listed === difatCount) break;
    fatCount = needed;
    difatCount = listed;
  }

  const total = fatCount + difatCount + dataSectors;
  const file = new Uint8Array((total + 1) * sectorSize);
  const view = new DataView(file.buffer);
  const u16 = (at: number, value: number) => view.setUint16(at, value, true);
  const u32 = (at: number, value: number) => view.setUint32(at, value, true);
  const offset = (sector: number) => (sector + 1) * sectorSize;
  const tableEntry = (sector: number, value: number) =>
    u32(offset(Math.floor(sector / perSector)) + 4 * (sector % perSector), value);
  for (let i = 0; i < fatCount * perSector; i++) tableEntry(i, none);
  for (let i = 0; i < fatCount; i++) tableEntry(i, fatSector);
  for (let i = 0; i < difatCount; i++) tableEntry(fatCount + i, difatSector);
  let next = fatCount + difatCount;
  /** Reserve consecutive sectors and link them. */
  function reserve(count: number): number {
    if (!count) return endOfChain;
    const start = next;
    for (let i = 1; i <= count; i++) tableEntry(next++, i === count ? endOfChain : start + i);
    return start;
  }
  const directoryStart = reserve(directorySectors);
  const miniTableStart = reserve(miniTableSectors);
  const miniStart = reserve(miniStreamSectors);
  for (const item of long) {
    item.start = reserve(Math.ceil(item.size / sectorSize));
    file.set(item.data!, offset(item.start));
  }
  for (let i = 0; i < miniTableSectors * perSector; i++) u32(offset(miniTableStart) + 4 * i, none);
  for (const { data, start, size } of short) {
    const count = Math.ceil(size / miniSize);
    for (let i = 0; i < count; i++)
      u32(offset(miniTableStart) + 4 * (start + i), i === count - 1 ? endOfChain : start + i + 1);
    if (size) file.set(data!, offset(miniStart) + start * miniSize);
  }
  const root = list[0]!;
  root.start = miniStart;
  root.size = miniSectors * miniSize;

  file.set(signature);
  u16(24, 0x3e);
  u16(26, 3);
  u16(28, 0xfffe);
  u16(30, 9);
  u16(32, 6);
  u32(44, fatCount);
  u32(48, directoryStart);
  u32(56, miniCutoff);
  u32(60, miniTableStart);
  u32(64, miniTableSectors);
  u32(68, difatCount ? fatCount : endOfChain);
  u32(72, difatCount);
  for (let i = 0; i < headerFat; i++) u32(76 + 4 * i, i < fatCount ? i : none);
  for (let i = 0; i < difatCount; i++) {
    const at = offset(fatCount + i);
    for (let j = 0; j < perSector - 1; j++) {
      const id = headerFat + i * (perSector - 1) + j;
      u32(at + 4 * j, id < fatCount ? id : none);
    }
    u32(at + sectorSize - 4, i === difatCount - 1 ? endOfChain : fatCount + i + 1);
  }
  for (let i = 0; i < directorySectors * (sectorSize / entrySize); i++) {
    const at = offset(directoryStart) + i * entrySize;
    const item = list[i];
    u32(at + 68, item?.left ?? none);
    u32(at + 72, item?.right ?? none);
    u32(at + 76, item?.child ?? none);
    if (!item) continue;
    for (let j = 0; j < item.name.length; j++) u16(at + 2 * j, item.name.charCodeAt(j));
    u16(at + 64, 2 * item.name.length + 2);
    file[at + 66] = item.type;
    file[at + 67] = item.red ? 0 : 1;
    u32(at + 116, item.start);
    u32(at + 120, item.size);
  }
  return file;
}
