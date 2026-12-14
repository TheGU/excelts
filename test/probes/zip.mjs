import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { zipSync, Unzip, UnzipInflate } from 'fflate';

const requireCandidate = createRequire(resolve(process.argv[2], 'package.json'));
const { ZipReader, Uint8ArrayReader } = requireCandidate('@zip.js/zip.js');

const fixtures = new Map();
for (const [method, level] of [
  ['stored', 0],
  ['deflated', 6],
]) {
  fixtures.set(method, zipSync({ 'tiny.txt': new TextEncoder().encode('hello') }, { level }));
}
const corrupt = new Map();
for (const [name, source] of fixtures) {
  const missingFooter = source.slice(0, -22);
  const crcMismatch = source.slice();
  // Both CRC fields must agree so the decoder checks the actual payload.
  const central = findSignature(crcMismatch, [0x50, 0x4b, 0x01, 0x02]);
  new DataView(crcMismatch.buffer, crcMismatch.byteOffset).setUint32(central + 16, 0, true);
  new DataView(crcMismatch.buffer, crcMismatch.byteOffset).setUint32(14, 0, true);
  corrupt.set(`${name}-missing-footer`, missingFooter);
  corrupt.set(`${name}-crc-mismatch`, crcMismatch);
}

function findSignature(bytes, signature) {
  return bytes.findIndex((byte, index) =>
    signature.every((value, offset) => bytes[index + offset] === value),
  );
}

function fflateRead(bytes, { budget = Infinity, cancel = false } = {}) {
  let total = 0;
  const unzip = new Unzip((entry) => {
    entry.ondata = (error, chunk) => {
      if (error) throw error;
      if (cancel) throw Error('cancelled');
      total += chunk.length;
      if (total > budget) throw Error('budget-exceeded');
    };
    entry.start();
  });
  unzip.register(UnzipInflate);
  try {
    unzip.push(bytes, true);
    return total;
  } catch (error) {
    return error.message;
  }
}

async function zipJsRead(bytes, { budget = Infinity, cancel = false } = {}) {
  let total = 0;
  const reader = new ZipReader(new Uint8ArrayReader(bytes), {
    checkSignature: true,
    useWebWorkers: false,
    strictness: 'strict',
    checkOverlappingEntry: true,
  });
  const controller = new AbortController();
  try {
    for await (const entry of reader.getEntriesGenerator()) {
      if (cancel) controller.abort();
      await entry.getData(
        new WritableStream({
          write(chunk) {
            total += chunk.length;
            if (total > budget) throw Error('budget-exceeded');
          },
        }),
        { signal: controller.signal },
      );
    }
    return total;
  } catch (error) {
    return error.message;
  } finally {
    await reader.close();
  }
}

for (const [name, bytes] of [...fixtures, ...corrupt]) {
  console.log(name, 'fflate', await fflateRead(bytes), 'zip.js', await zipJsRead(bytes));
}
for (const [name, bytes] of fixtures) {
  console.log(
    `${name}-low-budget`,
    'fflate',
    await fflateRead(bytes, { budget: 2 }),
    'zip.js',
    await zipJsRead(bytes, { budget: 2 }),
  );
  console.log(
    `${name}-cancel`,
    'fflate',
    await fflateRead(bytes, { cancel: true }),
    'zip.js',
    await zipJsRead(bytes, { cancel: true }),
  );
}
