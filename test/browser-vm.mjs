// Load trusted local scripts with Web APIs and a separate set of JS intrinsics.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createContext, runInContext } from 'node:vm';

export function browserScript(filename, name = 'ExcelTS', loader = 'global') {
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
    DOMException,
    Response,
    Blob,
    crypto,
    setTimeout,
    clearTimeout,
    setInterval,
    clearInterval,
    queueMicrotask,
  });
  runInContext('globalThis.window = globalThis.self = globalThis', context);
  let register;
  if (loader === 'amd') {
    context.define = Object.assign(
      (dependencies, factory) => {
        assert.deepEqual(Array.from(dependencies), []);
        assert.equal(register, undefined, 'expected one anonymous AMD module');
        register = factory;
      },
      { amd: {} },
    );
  }
  runInContext(readFileSync(filename, 'utf8'), context, { filename, timeout: 30_000 });
  for (const key of ['require', 'process', 'Buffer', 'module', 'exports'])
    assert.equal(context[key], undefined, filename + ' exposed ' + key);
  if (loader === 'amd') assert.equal(typeof register, 'function', 'missing AMD registration');
  const api = loader === 'amd' ? register() : context[name];
  if (loader === 'amd') assert.equal(context[name], undefined, 'AMD must leave globals alone');
  assert.equal(typeof api?.Workbook, 'function', filename + ' must expose ' + name);
  return { api, Bytes: runInContext('Uint8Array', context), filename };
}
