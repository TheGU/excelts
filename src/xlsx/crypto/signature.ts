// Every load looks for a compound file, so this stays apart from its reader.
export const signature: readonly number[] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export function isCompound(bytes: Uint8Array): boolean {
  return signature.every((byte, i) => bytes[i] === byte);
}
