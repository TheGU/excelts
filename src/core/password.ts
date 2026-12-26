// The password hashing that OOXML shares between protection and encryption.

/** Excel takes no more hash rounds than this. */
export const maxSpinCount = 10_000_000;

export function base64(bytes: Uint8Array): string {
  return btoa(String.fromCharCode(...bytes));
}

/** The first round: the salt and then the password in UTF-16LE. */
export async function saltedHash(
  algorithm: string,
  salt: Uint8Array,
  password: string,
): Promise<ArrayBuffer> {
  const input = new Uint8Array(salt.length + password.length * 2);
  input.set(salt);
  const chars = new DataView(input.buffer, salt.length);
  for (let i = 0; i < password.length; i++) chars.setUint16(2 * i, password.charCodeAt(i), true);
  const hash = await crypto.subtle.digest(algorithm, input);
  input.fill(0);
  return hash;
}

/** Hash the last hash with the round number, `spinCount` times. Encryption puts
 * the number first and protection puts it last. Resolves to null once `proceed`
 * says that nothing waits for the result. */
export async function spunHash(
  algorithm: string,
  first: ArrayBuffer,
  spinCount: number,
  numberFirst: boolean,
  proceed: () => boolean,
): Promise<ArrayBuffer | null> {
  let hash = first;
  const block = new Uint8Array(first.byteLength + 4);
  const number = new DataView(block.buffer, numberFirst ? 0 : first.byteLength, 4);
  for (let i = 0; i < spinCount; i++) {
    if (!proceed()) return null;
    block.set(new Uint8Array(hash), numberFirst ? 4 : 0);
    number.setUint32(0, i, true);
    hash = await crypto.subtle.digest(algorithm, block);
  }
  return hash;
}
