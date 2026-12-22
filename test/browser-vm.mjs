// Load trusted local scripts with Web APIs and a separate set of JS intrinsics.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createContext, runInContext } from 'node:vm';

export function browserScript(filename, name = 'ExcelTS') {
  const context = createContext({
    atob,
    btoa,
    structuredClone,
    TextEncoder,
    TextDecoder,
    URL,
    performance,
    ReadableStream,
    WritableStream,
    TransformStream,
    DecompressionStream,
    CompressionStream,
    AbortController,
    AbortSignal,
    Blob,
    crypto,
    setTimeout,
    clearTimeout,
    setInterval,
    clearInterval,
    queueMicrotask,
  });
  runInContext('globalThis.window = globalThis.self = globalThis', context);
  runInContext(readFileSync(filename, 'utf8'), context, { filename, timeout: 30_000 });
  for (const key of ['require', 'process', 'Buffer', 'module', 'exports'])
    assert.equal(context[key], undefined, filename + ' exposed ' + key);
  assert.equal(typeof context[name]?.Workbook, 'function', filename + ' must expose ' + name);
  return { api: context[name], Bytes: runInContext('Uint8Array', context), filename };
}
