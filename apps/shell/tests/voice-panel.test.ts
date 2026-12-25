import { describe, expect, it } from 'vitest'
import { panelEnd, panelOutcomeAsk } from '../src/main/voice/voice-panel'

describe('a panel that was handed a request', () => {
  it('has ended two quiet looks after it worked', () => {
    expect(panelEnd({ wasBusy: true, idle: 1, looks: 40 })).toBeNull()
    expect(panelEnd({ wasBusy: true, idle: 2, looks: 40 })).toBe('ended')
  })

  it('is given a quarter of a minute to start, and is told of when it never does', () => {
    expect(panelEnd({ wasBusy: false, idle: 14, looks: 14 })).toBeNull()
    expect(panelEnd({ wasBusy: false, idle: 15, looks: 15 })).toBe('idle')
  })

  it('is not watched beyond half an hour, and that is told too', () => {
    expect(panelEnd({ wasBusy: true, idle: 0, looks: 1800 })).toBeNull()
    expect(panelEnd({ wasBusy: true, idle: 0, looks: 1801 })).toBe('long')
  })
})

describe('what the model is asked to tell', () => {
  const ask = { request: 'make a deck', panel: 'Done.', said: 'make a deck', notes: '' }

  it('says how the watching ended', () => {
    expect(panelOutcomeAsk({ ...ask, end: 'ended' })).toContain('has stopped working')
    expect(panelOutcomeAsk({ ...ask, end: 'idle' })).toContain('not been seen to start')
    expect(panelOutcomeAsk({ ...ask, end: 'long' })).toContain('not watched any longer')
  })

  it('names the document when it is not the one in front', () => {
    expect(panelOutcomeAsk({ ...ask, end: 'ended' })).not.toContain('not the document in front')
    expect(panelOutcomeAsk({ ...ask, end: 'ended', behind: 'Q3.pptx' })).toContain(
      'the panel of "Q3.pptx", which is not the document in front',
    )
    expect(panelOutcomeAsk({ ...ask, end: 'ended', behind: '' })).toContain(
      'a document that is not the one in front',
    )
  })

  it('answers in the language of the command and keeps what the user asked to keep in mind', () => {
    expect(panelOutcomeAsk({ ...ask, end: 'ended' })).toContain('reply in English')
    expect(panelOutcomeAsk({ ...ask, end: 'ended', notes: 'Call me Lin.' })).toContain(
      'The user asked to keep in mind: Call me Lin.',
    )
  })
})
