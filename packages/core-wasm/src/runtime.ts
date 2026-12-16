/// <reference lib="dom" />
/**
 * Runs the wasm cores of packages/core-wasm/rust.
 *
 * Each module is compiled once per realm (synchronously: both are a few
 * dozen KB, well under the size browsers compile on the main thread) and
 * instantiated afresh for every operation, so whatever memory an operation
 * grew is released with its instance instead of staying with the page.
 *
 * The ABI is bytes in, bytes out: the input is copied into memory from
 * `alloc`, an entry point returns 0 (done), 1 (refused, the answer says why)
 * or 2 (nothing), and the answer is read from `result_ptr` / `result_len`.
 */

interface CoreExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
}

/** A base64 string as bytes (the embedded modules ship as base64). */
export function decodeBase64(text: string): Uint8Array<ArrayBuffer> {
  // the built-in decoder (Chromium 140+) is about ten times faster than the loop
  const fromBase64 = (Uint8Array as { fromBase64?: (text: string) => Uint8Array<ArrayBuffer> })
    .fromBase64
  if (fromBase64) return fromBase64(text)
  const binary = atob(text)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i)
  return bytes
}

/** The compiled module, made on first use. */
export function lazyModule(base64: string): () => WebAssembly.Module {
  let module: WebAssembly.Module | undefined
  return () => (module ??= new WebAssembly.Module(decodeBase64(base64)))
}

/** One instance: one operation's worth of memory. */
export class CoreInstance<E extends CoreExports> {
  readonly exports: E

  constructor(module: WebAssembly.Module) {
    this.exports = new WebAssembly.Instance(module, {}).exports as unknown as E
  }

  /** Copies `bytes` into the instance; the pointer and length to pass on. */
  put(bytes: Uint8Array): [number, number] {
    const ptr = this.exports.alloc(bytes.length) >>> 0
    new Uint8Array(this.exports.memory.buffer, ptr, bytes.length).set(bytes)
    return [ptr, bytes.length]
  }

  /** A copy of the last answer, independent of the instance's memory. */
  answer(): Uint8Array<ArrayBuffer> {
    const ptr = this.exports.result_ptr() >>> 0
    const len = this.exports.result_len() >>> 0
    return new Uint8Array(this.exports.memory.buffer, ptr, len).slice()
  }
}

/** Reads an answer front to back. */
export class AnswerReader {
  private at = 0
  private readonly view: DataView

  constructor(readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  }

  u32(): number {
    const value = this.view.getUint32(this.at, true)
    this.at += 4
    return value
  }

  f64(): number {
    const value = this.view.getFloat64(this.at, true)
    this.at += 8
    return value
  }

  /** a u32 length and that many bytes (a view into the answer) */
  bytesField(): Uint8Array {
    const len = this.u32()
    const out = this.bytes.subarray(this.at, this.at + len)
    this.at += len
    return out
  }

  /** a u32 count of UTF-16 units and the units, as a string (lone surrogates kept) */
  utf16(): string {
    const units = this.u32()
    let out = ''
    for (let i = 0; i < units; i++) {
      out += String.fromCharCode(this.view.getUint16(this.at, true))
      this.at += 2
    }
    return out
  }

  /** the rest of the answer */
  rest(): Uint8Array {
    const out = this.bytes.subarray(this.at)
    this.at = this.bytes.length
    return out
  }
}
