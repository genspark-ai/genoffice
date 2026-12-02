import { describe, it, expect } from 'vitest'
import { transitionSoundLabel } from '../src/renderer/transition-sounds'

describe('transition sound names', () => {
  it("a built-in sound a deck carries goes by PowerPoint's name; any other by its file", () => {
    expect(transitionSoundLabel('applause.wav')).toBe('Applause')
    expect(transitionSoundLabel('CASHREG.WAV')).toBe('Cash Register')
    expect(transitionSoundLabel('type.wav')).toBe('Typewriter')
    expect(transitionSoundLabel('ding.wav')).toBe('ding.wav')
  })
})
