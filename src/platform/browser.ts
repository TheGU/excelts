export async function saveFile(_path: string, _bytes: Uint8Array): Promise<void> {
  throw new Error('File output requires Node.js. Use xlsx.writeBuffer() in the browser.');
}

export function fileSource(_path: string): AsyncIterable<Uint8Array> {
  throw new Error('File input requires Node.js.');
}
