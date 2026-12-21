import { describe, expect, it } from 'vitest'
import { type RunWindow, createSpeechScorer } from '../src/renderer/src/voice/speech-model'

describe('createSpeechScorer', () => {
  const ramp = (from: number, length: number): Float32Array =>
    Float32Array.from({ length }, (_, i) => from + i)

  function recorded(scores: number[]): {
    run: RunWindow
    inputs: Float32Array[]
    states: number[]
  } {
    const inputs: Float32Array[] = []
    const states: number[] = []
    const run: RunWindow = async (input, state) => {
      inputs.push(input)
      states.push(state[0]!)
      return { speech: scores[inputs.length - 1] ?? 0, state: Float32Array.of(inputs.length) }
    }
    return { run, inputs, states }
  }

  it('reads a frame as windows of 512 samples, each after the last 64 of the one before', async () => {
    const { run, inputs, states } = recorded([0.2, 0.9])
    const score = createSpeechScorer(run)
    expect(await score(ramp(0, 1024))).toBe(0.9)
    expect(inputs.map((input) => input.length)).toEqual([576, 576])
    expect([...inputs[0]!.subarray(0, 64)]).toEqual(Array(64).fill(0))
    expect(inputs[0]![64]).toBe(0)
    expect(inputs[0]![575]).toBe(511)
    expect(inputs[1]![0]).toBe(448)
    expect(inputs[1]![64]).toBe(512)
    // each window gets the state the one before it left
    expect(states).toEqual([0, 1])
  })

  it('keeps what does not fill a window for the next frame, and its last score meanwhile', async () => {
    const { run, inputs } = recorded([0.7, 0.1])
    const score = createSpeechScorer(run)
    expect(await score(ramp(0, 300))).toBe(0)
    expect(inputs).toHaveLength(0)
    expect(await score(ramp(300, 300))).toBe(0.7)
    expect(inputs[0]![575]).toBe(511)
    expect(await score(ramp(600, 100))).toBe(0.7)
    expect(await score(ramp(700, 400))).toBe(0.1)
    expect(inputs[1]![64]).toBe(512)
  })

  it('starts over after a reset', async () => {
    const { run, inputs, states } = recorded([0.9, 0.3])
    const score = createSpeechScorer(run)
    await score(ramp(1, 700))
    score.reset()
    expect(await score(ramp(5000, 512))).toBe(0.3)
    expect([...inputs[1]!.subarray(0, 64)]).toEqual(Array(64).fill(0))
    expect(inputs[1]![64]).toBe(5000)
    expect(states[1]).toBe(0)
  })
})
