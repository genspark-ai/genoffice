/// <reference lib="dom" />
/**
 * The wasm core of @genoffice/compound-file: the OLE2 compound-file reader
 * and the Package-object writer and reader
 * (packages/core-wasm/rust/src/ole.rs).
 */
import { AnswerReader, CoreInstance, lazyModule } from './runtime'
import { OLE_WASM } from './ole-wasm.generated'

interface OleExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
  ole_open(ptr: number, len: number, maxBytes: number): number
  ole_write_package(ptr: number, len: number): number
  ole_read_package(ptr: number, len: number, maxBytes: number): number
}

const oleModule = lazyModule(OLE_WASM)
const utf8 = new TextDecoder('utf-8')

export type CoreOleOpen =
  | { ok: true; streams: Array<[string, Uint8Array]> }
  | { ok: false; code: 'empty' | 'too_large' | 'not_cfb' | 'truncated' | 'corrupt'; reason: string }

const FAILURES = ['empty', 'too_large', 'not_cfb', 'truncated', 'corrupt'] as const

/**
 * The streams of a compound file, in directory order, by path below the root
 * entry, without producer markers or repeated names.
 */
export function oleOpen(bytes: Uint8Array, maxBytes: number): CoreOleOpen {
  let core: CoreInstance<OleExports>
  let status: number
  try {
    core = new CoreInstance<OleExports>(oleModule())
    const [ptr, len] = core.put(bytes)
    status = core.exports.ole_open(ptr, len, maxBytes)
  } catch (err) {
    // a trap: the instance ran out of memory on a damaged file
    return { ok: false, code: 'corrupt', reason: err instanceof Error ? err.message : String(err) }
  }
  const answer = new AnswerReader(core.answer())
  if (status !== 0) {
    const code = FAILURES[answer.u32() - 1] ?? 'corrupt'
    return { ok: false, code, reason: utf8.decode(answer.bytesField()) }
  }
  const streams: Array<[string, Uint8Array]> = []
  for (let n = answer.u32(); n > 0; n--) {
    const name = answer.utf16()
    // each stream its own buffer: callers read them through `.buffer`
    streams.push([name, answer.bytesField().slice()])
  }
  return { ok: true, streams }
}

function unitsOf(text: string): Uint8Array {
  const out = new Uint8Array(4 + text.length * 2)
  const view = new DataView(out.buffer)
  view.setUint32(0, text.length, true)
  for (let i = 0; i < text.length; i++) view.setUint16(4 + i * 2, text.charCodeAt(i), true)
  return out
}

/** The compound file of a Package object holding the file. */
export function oleWritePackage(fileName: string, data: Uint8Array): Uint8Array {
  const name = unitsOf(fileName)
  const input = new Uint8Array(name.length + data.length)
  input.set(name)
  input.set(data, name.length)
  const core = new CoreInstance<OleExports>(oleModule())
  const [ptr, len] = core.put(input)
  if (core.exports.ole_write_package(ptr, len) !== 0) {
    throw new Error('the package object cannot be written')
  }
  return core.answer()
}

/** The file a Package object carries; null when the bytes are not such an object. */
export function oleReadPackage(
  bytes: Uint8Array,
  maxBytes: number,
): { fileName: string; data: Uint8Array } | null {
  try {
    const core = new CoreInstance<OleExports>(oleModule())
    const [ptr, len] = core.put(bytes)
    if (core.exports.ole_read_package(ptr, len, maxBytes) !== 0) return null
    const answer = new AnswerReader(core.answer())
    const fileName = answer.utf16()
    return { fileName, data: answer.rest().slice() }
  } catch {
    return null
  }
}
