import { byteView } from '../../core/bytes.js';
import { collectBytes } from '../../platform/streams.js';
import { Budget, invalid, type XlsxReadOptions } from './budget.js';

// Base64 is a document transport. It does not change ZIP parsing, XML part
// readers or the Node streaming reader. Bound the encoded input before decoding.
export class WorkbookInput {
  readonly budget: Budget;
  readonly #base64: boolean;

  constructor(options?: XlsxReadOptions) {
    this.budget = new Budget(options);
    this.budget.checkpoint();
    const { base64 = false } = options ?? {};
    if (typeof base64 !== 'boolean') throw new TypeError('Expected a boolean base64 option');
    this.#base64 = base64;
  }

  snapshot(input: Uint8Array | ArrayBuffer | string): Uint8Array {
    if (typeof input === 'string' && this.#base64) {
      this.budget.check('maxInputBytes', input.length);
      return this.#decode(input);
    }
    const bytes = byteView(input);
    // The message ExcelJS surfaces from JSZip for the same input.
    if (!bytes)
      throw new TypeError(
        "Can't read the data of 'the loaded zip file'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?",
      );
    this.budget.check('maxInputBytes', bytes.byteLength);
    return this.#base64 ? this.#decode(bytes) : bytes.slice();
  }

  async collect(source: AsyncIterable<Uint8Array>): Promise<Uint8Array> {
    const bytes = await collectBytes(source, this.budget);
    return this.#base64 ? this.#decode(bytes) : bytes;
  }

  #decode(input: string | Uint8Array): Uint8Array {
    this.budget.checkpoint();
    let binary: string;
    try {
      binary = atob(standardAlphabet(input));
    } catch {
      return invalid('ARCHIVE');
    }
    this.budget.checkpoint();
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    this.budget.checkpoint();
    return bytes;
  }
}

// atob accepts ASCII whitespace and omitted padding. Normalize URL-safe
// digits in a single bounded allocation, even for a long run of '-' or '_'.
function standardAlphabet(input: string | Uint8Array): string {
  if (typeof input === 'string' && !input.includes('-') && !input.includes('_')) return input;
  const bytes = new Uint8Array(input.length);
  for (let i = 0; i < input.length; i++) {
    const c = typeof input === 'string' ? input.charCodeAt(i) : input[i]!;
    if (c > 127) throw new TypeError('Expected ASCII');
    bytes[i] = c === 45 ? 43 : c === 95 ? 47 : c;
  }
  return new TextDecoder().decode(bytes);
}
