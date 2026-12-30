import { beforeEach, describe, expect, it, vi } from 'vitest'
import type { AiSettings } from '@genoffice/ai-provider'

const calls: Array<{ reply: (text: string) => void; fail: () => void }> = []
vi.mock('../src/renderer/narration/llm', () => ({
  askModel: () =>
    new Promise<string>((resolve, reject) => {
      calls.push({ reply: resolve, fail: () => reject(new Error('refused')) })
    }),
  replyJson: (text: string) => JSON.parse(text),
}))

import {
  forgetVideoQuestions,
  heldVideoQuestions,
  readVideoQuestions,
} from '../src/renderer/narration/questions'

const model = (name: string): AiSettings => ({ provider: name }) as unknown as AiSettings
const questions = (q: string): string => JSON.stringify({ questions: [{ q, options: ['A', 'B'] }] })
const settle = (): Promise<void> => new Promise((r) => setTimeout(r, 0))
const read = (deck: string, by = 'one'): void =>
  readVideoQuestions('narration', deck, 'English', {}, model(by))
const held = (): string | undefined => heldVideoQuestions('narration')?.questions[0]?.question

describe('the questions of a deck', () => {
  beforeEach(() => {
    forgetVideoQuestions()
    calls.length = 0
  })

  it('are read once, however often they are asked for', async () => {
    read('deck')
    read('deck')
    expect(calls).toHaveLength(1)
    calls[0]!.reply(questions('Who listens?'))
    await settle()
    read('deck')
    expect(calls).toHaveLength(1)
    expect(held()).toBe('Who listens?')
  })

  it('are read again by the model now set, and the earlier reply is dropped', async () => {
    read('deck', 'one')
    read('deck', 'two')
    expect(calls).toHaveLength(2)
    calls[0]!.reply(questions('From the first'))
    await settle()
    expect(held()).toBeUndefined()
    calls[1]!.reply(questions('From the second'))
    await settle()
    expect(held()).toBe('From the second')
  })

  it('that arrived before the model was changed are the ones kept', async () => {
    read('deck', 'one')
    calls[0]!.reply(questions('From the first'))
    await settle()
    read('deck', 'two')
    expect(calls).toHaveLength(1)
    expect(held()).toBe('From the first')
  })

  it('that failed are asked for again', async () => {
    read('deck', 'one')
    calls[0]!.fail()
    await settle()
    expect(heldVideoQuestions('narration')).toMatchObject({ questions: [], failed: true })
    read('deck', 'two')
    expect(calls).toHaveLength(2)
    calls[1]!.reply(questions('From the second'))
    await settle()
    expect(heldVideoQuestions('narration')?.failed).toBeUndefined()
    expect(held()).toBe('From the second')
  })

  it('of a deck that reads otherwise replace the ones being read', async () => {
    read('deck')
    read('deck, changed')
    calls[0]!.reply(questions('Of the old'))
    calls[1]!.reply(questions('Of the new'))
    await settle()
    expect(heldVideoQuestions('narration')).toMatchObject({ deck: 'deck, changed' })
    expect(held()).toBe('Of the new')
  })

  it('of the last file do not arrive in the next', async () => {
    read('deck')
    forgetVideoQuestions()
    calls[0]!.reply(questions('Of the last file'))
    await settle()
    expect(heldVideoQuestions('narration')).toBeUndefined()
  })
})
