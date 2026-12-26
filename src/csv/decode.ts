type Consume = (text: string) => boolean;
type Decode = (bytes?: Uint8Array) => boolean;

// Feed bounded blocks to the parser so it can count fields and stop early
// without first allocating the entire hex or Base64 representation.
function byteDecoder(label: string, consume: Consume): Decode {
  const base64 = label === 'base64' || label === 'base64url';
  const ascii = label === 'ascii';
  let tail = '';

  function encode(text: string): string {
    const result = btoa(text);
    return label === 'base64url'
      ? result.replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, '')
      : result;
  }

  return (bytes) => {
    if (!bytes) {
      if (!tail) return false;
      const last = encode(tail);
      tail = '';
      return consume(last);
    }
    for (let i = 0; i < bytes.length; i += 8192) {
      const block = bytes.subarray(i, i + 8192);
      if (label === 'hex') {
        let text = '';
        for (const byte of block) text += byte.toString(16).padStart(2, '0');
        if (consume(text)) return true;
        continue;
      }
      // WHATWG decoders treat ASCII and Latin-1 as Windows-1252. Node
      // clears the high bit for ASCII and maps Latin-1 bytes directly.
      let text = String.fromCharCode(...(ascii ? block.map((byte) => byte & 0x7f) : block));
      if (base64) {
        // Only the last group may contain padding. Keep at most two bytes.
        text = tail + text;
        const end = text.length - (text.length % 3);
        tail = text.slice(end);
        text = encode(text.slice(0, end));
      }
      if (consume(text)) return true;
    }
    return false;
  };
}

// Calling without bytes flushes the decoder at EOF or before a text chunk.
export function csvDecoder(encoding: string | undefined, consume: Consume): Decode {
  const label = (encoding ?? 'utf-8').toLowerCase();
  if (['ascii', 'latin1', 'binary', 'hex', 'base64', 'base64url'].includes(label))
    return byteDecoder(label, consume);
  const utf16 = ['utf16le', 'utf-16le', 'ucs2', 'ucs-2'].includes(label);
  const decoder = new TextDecoder(utf16 ? 'utf-16le' : label, { fatal: true, ignoreBOM: true });
  return (bytes) => consume(decoder.decode(bytes, { stream: bytes !== undefined }));
}
