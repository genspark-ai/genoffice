/// <reference lib="dom" />
/**
 * The wasm core of @genoffice/pdf2docx's text analysis
 * (packages/core-wasm/rust/src/pdf): numbers in, numbers out. The record
 * layouts are the caller's business (packages/pdf2docx/src/analyze/text-core.ts);
 * this file only runs the module.
 *
 * Unlike the other cores, one instance serves many calls: a page analysis
 * makes dozens, many on a handful of chars, and instantiating costs more
 * than those calls. Each call starts by releasing what the previous one
 * allocated; an instance whose memory grew past MAX_RETAINED_BYTES is dropped
 * after its call, so a huge page never pins its memory.
 */
import { PDF_WASM } from './pdf-wasm.generated'
import { decodeBase64 } from './runtime'

interface PdfExports {
  memory: WebAssembly.Memory
  pdf_begin(): void
  pdf_input(n: number): number
  pdf_result_ptr(): number
  pdf_result_len(): number
  pdf_prepare(ptr: number, n: number): number
  pdf_lines(ptr: number, n: number): number
  pdf_units(ptr: number, n: number): number
}

export type PdfEntry = 'pdf_prepare' | 'pdf_lines' | 'pdf_units'

let compiled: WebAssembly.Module | undefined
/** compiling failed (no WebAssembly, or a CSP without 'wasm-unsafe-eval'):
 * the TypeScript does all the work from then on */
let unavailable = false

/**
 * Whether the module is compiled; `compile` compiles it now if not.
 * Compiling (and V8's lazy first compile of each function) costs a few
 * milliseconds, more than a small document's whole analysis saves, so the
 * caller compiles only for work big enough to pay it back.
 */
export function pdfCoreReady(compile: boolean): boolean {
  if (!compiled && compile && !unavailable) {
    try {
      compiled = new WebAssembly.Module(decodeBase64(PDF_WASM))
    } catch {
      unavailable = true
    }
  }
  return compiled !== undefined
}

/** memory an idle instance may keep between calls */
const MAX_RETAINED_BYTES = 32 * 1024 * 1024

let current: PdfExports | null = null

function instance(): PdfExports {
  if (!compiled) throw new Error('pdf core: module not compiled')
  current ??= new WebAssembly.Instance(compiled, {}).exports as unknown as PdfExports
  return current
}

/** bytes of memory the live instance holds (0 without one): for tests */
export function pdfCoreMemoryBytes(): number {
  return current ? current.memory.buffer.byteLength : 0
}

/**
 * Runs one entry point. `fill` writes the input into the Float64Array it is
 * given (`length` numbers); `read` gets the answer as a view into the
 * instance's memory, valid only until `read` returns. Returns null when the
 * core declines the input (status 2) or traps: the caller then runs the
 * TypeScript, whose answer is the reference. Call `pdfCoreReady` first.
 */
export function runPdfCore<T>(
  entry: PdfEntry,
  length: number,
  records: number,
  fill: (input: Float64Array) => boolean,
  read: (answer: Float64Array) => T,
): T | null {
  let core: PdfExports
  try {
    core = instance()
    core.pdf_begin()
  } catch {
    current = null
    return null
  }
  let answer: T | null = null
  try {
    const ptr = core.pdf_input(length) >>> 0
    if (!fill(new Float64Array(core.memory.buffer, ptr, length))) return null
    if (core[entry](ptr, records) === 0) {
      const at = core.pdf_result_ptr() >>> 0
      const len = core.pdf_result_len() >>> 0
      answer = read(new Float64Array(core.memory.buffer, at, len))
    }
  } catch (err) {
    // a trap (out of memory) leaves the instance unusable: start over
    current = null
    if (err instanceof WebAssembly.RuntimeError || err instanceof RangeError) return null
    throw err
  } finally {
    if (current && current.memory.buffer.byteLength > MAX_RETAINED_BYTES) current = null
  }
  return answer
}
