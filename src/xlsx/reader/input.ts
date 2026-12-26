import { byteView } from '../../core/bytes.js';
import { collectBytes } from '../../platform/streams.js';
import { Budget, invalid, type XlsxReadOptions } from './budget.js';

// Base64 is a document transport. It does not change ZIP parsing, XML part
// readers or the Node streaming reader. Bound the encoded input before decoding.
export class WorkbookInput {
  readonly budget: Budget;
  readonly #base64: boolean;
  /** An empty password counts as none. */
  readonly password: string | undefined;

  constructor(options?: XlsxReadOptions | null) {
    this.budget = new Budget(options);
    this.budget.checkpoint();
    const { base64 = false, password } = options ?? {};
    if (typeof base64 !== 'boolean') throw new TypeError('Expected a boolean base64 option');
    if (password != null && typeof password !== 'string')
      throw new TypeError('Expected a password string');
    this.password = password || undefined;
    this.#base64 = base64;
  }

  /** The bytes of a loaded document. Bytes that the caller can still change are
   * copied before the first await. */
  async bytes(source: unknown): Promise<Uint8Array> {
    let input = source;
    // The other types that JSZip reads for ExcelJS.
    if (isThenable(input)) input = await this.budget.wait(async () => source);
    let owned = false;
    if (isBlob(input)) {
      const blob = input;
      this.budget.check('maxInputBytes', blob.size);
      input = await this.budget.wait(() => blob.arrayBuffer());
      owned = true;
    }
    if (typeof input === 'string') {
      this.budget.check('maxInputBytes', input.length);
      return this.#base64 ? this.#decode(input) : binaryBytes(input);
    }
    if (Array.isArray(input)) {
      this.budget.check('maxInputBytes', input.length);
      input = Uint8Array.from(input as number[]);
      owned = true;
    }
    const bytes = byteView(input);
    // The message ExcelJS surfaces from JSZip for the same input.
    if (!bytes)
      throw new TypeError(
        "Can't read the data of 'the loaded zip file'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?",
      );
    this.budget.check('maxInputBytes', bytes.byteLength);
    if (this.#base64) return this.#decode(bytes);
    return owned ? bytes : bytes.slice();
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
    const bytes = binaryBytes(binary);
    this.budget.checkpoint();
    return bytes;
  }
}

function isThenable(input: unknown): boolean {
  return typeof (input as PromiseLike<unknown> | null | undefined)?.then === 'function';
}

// A Blob or File of another window has its own class but the same tag.
function isBlob(input: unknown): input is Blob {
  return /^\[object (?:Blob|File)\]$/.test(Object.prototype.toString.call(input));
}

// The low byte of every character, as in JSZip.
function binaryBytes(text: string): Uint8Array {
  const bytes = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i);
  return bytes;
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
