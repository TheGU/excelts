import { writeFile } from 'node:fs/promises';
import { createReadStream } from 'node:fs';

export function saveFile(path: string, bytes: Uint8Array): Promise<void> {
  return writeFile(path, bytes);
}

export function fileSource(path: string): AsyncIterable<Uint8Array> {
  return createReadStream(path);
}

export { createOutput } from './output-node.js';
export { createSpool } from './spool-node.js';

export { stageInput } from './input-node.js';
export { EventEmitter as ReaderEvents } from 'node:events';
