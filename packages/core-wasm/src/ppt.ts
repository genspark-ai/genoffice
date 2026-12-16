/// <reference lib="dom" />
/**
 * The wasm core of @genoffice/ppt2pptx: the PowerPoint Document reader and
 * the .pptx writer (packages/core-wasm/rust/src/ppt). The OLE2 container is
 * opened by the caller; this takes its streams.
 */
import { AnswerReader, CoreInstance, lazyModule } from './runtime'
import { PPT_WASM } from './ppt-wasm.generated'

interface PptExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
  ppt_convert(ptr: number, len: number): number
  ppt_parse(ptr: number, len: number): number
  ppt_picture(ptr: number, len: number): number
}

const pptModule = lazyModule(PPT_WASM)
const utf8 = new TextDecoder('utf-8')
const utf8Encoder = new TextEncoder()

export interface PptStreams {
  document: Uint8Array
  currentUser: Uint8Array | null
  pictures: Uint8Array | null
}

/**
 * A refusal: a LegacyPptError's code (an index into LEGACY_PPT_ERROR_CODES)
 * and detail, or the point where the TypeScript reader ran out of call stack.
 */
export type PptCoreFailure =
  | { ok: false; stackOverflow: false; code: number; detail: string | undefined }
  | { ok: false; stackOverflow: true }

export interface PptConvertOptions {
  /** the writer's field counter before this conversion */
  fieldCounter: number
  dosTime: number
  dosDate: number
  /** UTF-8 of lone surrogates: true keeps them (3 bytes each), false writes U+FFFD */
  keepLoneSurrogates: boolean
  /** the datetime1 field text */
  date: string
}

export type PptConvertAnswer =
  | {
      ok: true
      fieldCounter: number
      slideCount: number
      warnings: string[]
      zip: Uint8Array
    }
  | PptCoreFailure

const MISSING = 0xffffffff

function input(streams: PptStreams, tail: Uint8Array[] = []): Uint8Array {
  const parts = [streams.document, streams.currentUser, streams.pictures]
  let total = 0
  for (const part of parts) total += 4 + (part?.length ?? 0)
  for (const part of tail) total += part.length
  const out = new Uint8Array(total)
  const view = new DataView(out.buffer)
  let at = 0
  for (const part of parts) {
    view.setUint32(at, part ? part.length : MISSING, true)
    at += 4
    if (part) {
      out.set(part, at)
      at += part.length
    }
  }
  for (const part of tail) {
    out.set(part, at)
    at += part.length
  }
  return out
}

function u32s(...values: number[]): Uint8Array {
  const out = new Uint8Array(values.length * 4)
  const view = new DataView(out.buffer)
  values.forEach((value, i) => view.setUint32(i * 4, value >>> 0, true))
  return out
}

function failure(status: number, answer: Uint8Array): PptCoreFailure {
  if (status === 3) return { ok: false, stackOverflow: true }
  const reader = new AnswerReader(answer)
  const code = reader.u32()
  const rest = reader.rest()
  return {
    ok: false,
    stackOverflow: false,
    code,
    detail: rest.length > 0 ? utf8.decode(rest) : undefined,
  }
}

/**
 * Run one entry point on a fresh instance. A trap (the instance's memory or
 * stack ran out) surfaces as the RangeError the TypeScript reader raised.
 * The answer is a view of the instance's memory: copy out what is kept.
 */
function run(
  entry: 'ppt_convert' | 'ppt_parse' | 'ppt_picture',
  bytes: Uint8Array,
): [number, Uint8Array] {
  try {
    const core = new CoreInstance<PptExports>(pptModule())
    const [ptr, len] = core.put(bytes)
    const status = core.exports[entry](ptr, len)
    const at = core.exports.result_ptr() >>> 0
    const size = core.exports.result_len() >>> 0
    return [status, new Uint8Array(core.exports.memory.buffer, at, size)]
  } catch (err) {
    if (err instanceof WebAssembly.RuntimeError) {
      // the stack runs into the data below it as an out-of-bounds access
      throw new RangeError(
        /out of bounds|call stack/i.test(err.message)
          ? 'Maximum call stack size exceeded'
          : err.message,
        { cause: err },
      )
    }
    throw err
  }
}

/** the status of a run that needs Math.sin / Math.cos of more arguments */
const NEEDS_TRIG = 4
/** runs before the core falls back to its own sin and cos (one more is all it ever needs) */
const MAX_TRIG_RUNS = 4

/**
 * Run a reading entry point, giving it this engine's Math.sin and Math.cos
 * of whatever angles the deck turns shapes by: V8's differ from the core's
 * own in the last bit now and then, and the TypeScript used V8's. A deck
 * without rotations runs once; one with them runs again with the values.
 */
function runWithTrig(
  entry: 'ppt_convert' | 'ppt_parse',
  streams: PptStreams,
  tail: Uint8Array[],
): [number, Uint8Array] {
  const known: number[] = []
  for (let attempt = 1; ; attempt++) {
    const trig = new Uint8Array(8 + known.length * 24)
    const view = new DataView(trig.buffer)
    view.setUint32(0, known.length, true)
    known.forEach((x, i) => {
      view.setFloat64(4 + i * 24, x, true)
      view.setFloat64(12 + i * 24, Math.sin(x), true)
      view.setFloat64(20 + i * 24, Math.cos(x), true)
    })
    view.setUint32(4 + known.length * 24, attempt === MAX_TRIG_RUNS ? 1 : 0, true)
    const [status, answer] = run(entry, input(streams, [...tail, trig]))
    if (status !== NEEDS_TRIG) return [status, answer]
    const reader = new AnswerReader(answer)
    for (let n = answer.length / 8; n > 0; n--) known.push(reader.f64())
  }
}

/** The .pptx package of a deck's streams. */
export function pptConvert(streams: PptStreams, options: PptConvertOptions): PptConvertAnswer {
  const counter = options.fieldCounter
  const date = utf8Encoder.encode(options.date)
  const tail = [
    u32s(
      counter % 0x100000000,
      Math.floor(counter / 0x100000000),
      options.dosTime,
      options.dosDate,
      options.keepLoneSurrogates ? 1 : 0,
      date.length,
    ),
    date,
  ]
  const [status, answer] = runWithTrig('ppt_convert', streams, tail)
  if (status !== 0) return failure(status, answer)
  const reader = new AnswerReader(answer)
  const low = reader.u32()
  const fieldCounter = reader.u32() * 0x100000000 + low
  const slideCount = reader.u32()
  const warnings: string[] = []
  for (let n = reader.u32(); n > 0; n--) warnings.push(utf8.decode(reader.bytesField()))
  return { ok: true, fieldCounter, slideCount, warnings, zip: reader.rest().slice() }
}

export type PptParseAnswer =
  | {
      ok: true
      /** the picture store's blip offsets in the Pictures stream (-1: a damaged entry) */
      pictureOffsets: number[]
      /** the model as JSON (see rust/src/ppt/json.rs) */
      json: string
    }
  | PptCoreFailure

/** The presentation model of a deck's streams. */
export function pptParse(streams: PptStreams): PptParseAnswer {
  const [status, answer] = runWithTrig('ppt_parse', streams, [])
  if (status !== 0) return failure(status, answer)
  const reader = new AnswerReader(answer)
  const pictureOffsets: number[] = []
  for (let n = reader.u32(); n > 0; n--) pictureOffsets.push(reader.f64())
  return { ok: true, pictureOffsets, json: utf8.decode(reader.rest()) }
}

/** media types in the order the core numbers them */
export const PPT_MEDIA_TYPES = [
  'image/png',
  'image/jpeg',
  'image/x-emf',
  'image/x-wmf',
  'image/bmp',
  'image/tiff',
] as const

/**
 * One OfficeArtBlip record (its bytes from the header to the end of its
 * claimed length or of the stream) decoded; null when it does not decode.
 */
export function pptPicture(
  blip: Uint8Array,
): { mediaType: (typeof PPT_MEDIA_TYPES)[number]; bytes: Uint8Array } | null {
  const [status, answer] = run('ppt_picture', blip)
  if (status !== 0) return null
  const reader = new AnswerReader(answer)
  const mediaType = PPT_MEDIA_TYPES[reader.u32()]!
  return { mediaType, bytes: reader.rest().slice() }
}
