import { describe, expect, it } from 'vitest'
import { workRowRunning } from '../src/renderer/ai/work-row'

describe('workRowRunning', () => {
  const step = { running: true }
  const done = {}

  it('runs until the answer starts', () => {
    expect(workRowRunning(true, true, { text: '', tools: [done] })).toBe(true)
    expect(workRowRunning(true, true, { text: 'Done.', tools: [done] })).toBe(false)
  })

  it('keeps running while a step runs after the model said something first', () => {
    expect(workRowRunning(true, true, { text: 'Let me read the sheet.', tools: [step] })).toBe(true)
    expect(
      workRowRunning(true, true, { text: 'Let me read the sheet.', tools: [done, step] }),
    ).toBe(true)
  })

  it('is over once the request is, and on every earlier reply', () => {
    expect(workRowRunning(false, true, { text: '', tools: [step] })).toBe(false)
    expect(workRowRunning(true, false, { text: '', tools: [step] })).toBe(false)
  })
})
