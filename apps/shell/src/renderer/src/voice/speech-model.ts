/**
 * Whether a stretch of sound is somebody speaking, from the Silero VAD model
 * (v5.1.2, MIT, github.com/snakers4/silero-vad) run in WebAssembly. A level
 * cannot tell a voice from typing, music or a fan; the model can.
 */
import * as ort from 'onnxruntime-web/wasm'
import wasmUrl from 'onnxruntime-web/ort-wasm-simd-threaded.wasm?url'
import modelUrl from './silero-vad-v5.onnx?url'

const WINDOW = 512
// the model reads each window after the tail of the one before it
const CONTEXT = 64
const STATE_SIZE = 2 * 128

export interface SpeechScorer {
  /** The likeliest any window that ended inside `frame` is to be speech, 0 to 1. */
  (frame: Float32Array): Promise<number>
  reset(): void
}

/** One window of `CONTEXT + WINDOW` samples at 16 kHz and the state the last one left. */
export type RunWindow = (
  input: Float32Array,
  state: Float32Array,
) => Promise<{ speech: number; state: Float32Array }>

/** Cuts frames of any length into the model's windows and carries its state between them. */
export function createSpeechScorer(run: RunWindow): SpeechScorer {
  let state: Float32Array = new Float32Array(STATE_SIZE)
  let context: Float32Array = new Float32Array(CONTEXT)
  let pending: Float32Array = new Float32Array(0)
  let last = 0
  const score = async (frame: Float32Array): Promise<number> => {
    const samples = new Float32Array(pending.length + frame.length)
    samples.set(pending)
    samples.set(frame, pending.length)
    let at = 0
    let most: number | null = null
    for (; at + WINDOW <= samples.length; at += WINDOW) {
      const input = new Float32Array(CONTEXT + WINDOW)
      input.set(context)
      input.set(samples.subarray(at, at + WINDOW), CONTEXT)
      context = samples.slice(at + WINDOW - CONTEXT, at + WINDOW)
      const out = await run(input, state)
      state = out.state
      most = Math.max(most ?? 0, out.speech)
    }
    pending = samples.slice(at)
    if (most !== null) last = most
    return last
  }
  score.reset = (): void => {
    state = new Float32Array(STATE_SIZE)
    context = new Float32Array(CONTEXT)
    pending = new Float32Array(0)
    last = 0
  }
  return score
}

/** Rejects where the model or its runtime cannot be loaded; the caller then goes by level. */
export async function loadSpeechScorer(sampleRate: number): Promise<SpeechScorer> {
  // one thread: more need a cross-origin isolated page, and a window takes a fraction of a millisecond
  ort.env.wasm.numThreads = 1
  ort.env.wasm.wasmPaths = { wasm: wasmUrl }
  const model = await (await fetch(modelUrl)).arrayBuffer()
  const session = await ort.InferenceSession.create(model, { executionProviders: ['wasm'] })
  const sr = new ort.Tensor('int64', BigInt64Array.from([BigInt(sampleRate)]), [])
  return createSpeechScorer(async (input, state) => {
    const out = await session.run({
      input: new ort.Tensor('float32', input, [1, input.length]),
      state: new ort.Tensor('float32', state, [2, 1, 128]),
      sr,
    })
    const speech = (out.output?.data as Float32Array | undefined)?.[0]
    const next = out.stateN?.data as Float32Array | undefined
    if (speech === undefined || !next) throw new Error('The speech model returned nothing.')
    return { speech, state: next }
  })
}
