export async function saveFile(_path: string, _bytes: Uint8Array): Promise<void> {
  throw new Error('File output requires Node.js. Use xlsx.writeBuffer() in the browser.');
}
