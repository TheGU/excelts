import { writeFile } from 'node:fs/promises';

export function saveFile(path: string, bytes: Uint8Array): Promise<void> {
  return writeFile(path, bytes);
}
