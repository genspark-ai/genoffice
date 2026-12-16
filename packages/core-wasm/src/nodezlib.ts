/// <reference lib="dom" />
/**
 * The wasm core of the browser's node:zlib inflate calls
 * (packages/core-wasm/rust/src/nodezlib.rs): zlib-rs run the way Node's
 * synchronous calls run zlib. The shim (packages/host/src/node-shims/zlib.ts)
 * turns a failure into the error Node throws.
 *
 * Unlike the other modules, one instance serves call after call: these calls
 * come often and are mostly small (a median package part is about half a
 * kilobyte), and making an instance costs more than inflating one. Each call
 * leaves its input and output on the instance's bump heap, so the instance is
 * dropped once its memory passes KEEP_BYTES (or a call traps), and the next
 * call starts a fresh one: what a large stream grew goes with it.
 */
import { AnswerReader, CoreInstance, lazyModule } from './runtime'
import { NODEZLIB_WASM } from './nodezlib-wasm.generated'

interface NodeZlibExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
  node_inflate(ptr: number, len: number, mode: number, cap: number): number
}

const zlibModule = lazyModule(NODEZLIB_WASM)
const utf8 = new TextDecoder('utf-8')

/** an instance is kept for the next call while its memory stays under this */
const KEEP_BYTES = 4 * 1024 * 1024
let kept: CoreInstance<NodeZlibExports> | null = null

/** the stream wrapper, as Node's zlib modes name it */
export const ZlibMode = { Inflate: 0, InflateRaw: 1, Gunzip: 2, Unzip: 3 } as const
export type ZlibMode = (typeof ZlibMode)[keyof typeof ZlibMode]

export type CoreInflate =
  | { ok: true; bytes: Uint8Array<ArrayBuffer> }
  | { ok: false; tooLarge: true }
  | { ok: false; tooLarge: false; errno: number; message: string }

/**
 * Inflates `bytes` as Node's inflateSync / inflateRawSync / gunzipSync /
 * unzipSync do, refusing past `maxOutput` bytes. Throws only on a trap (the
 * instance could not grow its memory).
 */
export function coreInflate(bytes: Uint8Array, mode: ZlibMode, maxOutput: number): CoreInflate {
  const core = kept ?? new CoreInstance<NodeZlibExports>(zlibModule())
  kept = null
  const [ptr, len] = core.put(bytes)
  const status = core.exports.node_inflate(ptr, len, mode, maxOutput)
  let result: CoreInflate
  if (status === 0) result = { ok: true, bytes: core.answer() }
  else if (status === 3) result = { ok: false, tooLarge: true }
  else {
    const answer = new AnswerReader(core.answer())
    const errno = answer.u32() | 0
    result = { ok: false, tooLarge: false, errno, message: utf8.decode(answer.bytesField()) }
  }
  if (core.exports.memory.buffer.byteLength <= KEEP_BYTES) kept = core
  return result
}
