import { describe, expect, it } from 'vitest'
import { formatWorkDuration, planWorkSessions } from '../src/AiWorkSession'

describe('formatWorkDuration', () => {
  it('counts seconds, then minutes and seconds, then hours and minutes', () => {
    expect(formatWorkDuration(0)).toBe('0s')
    expect(formatWorkDuration(8_400)).toBe('8s')
    expect(formatWorkDuration(52_000)).toBe('52s')
    expect(formatWorkDuration(219_000)).toBe('3m 39s')
    expect(formatWorkDuration(3_720_000)).toBe('1h 2m')
  })

  it('never shows a negative count', () => {
    expect(formatWorkDuration(-500)).toBe('0s')
  })
})

describe('planWorkSessions', () => {
  const user = { role: 'user', text: 'write an article' }
  const round = (text: string, tools: number) => ({
    role: 'assistant',
    text,
    tools: Array.from({ length: tools }, () => ({})),
  })

  it('draws the rounds of one request as a single session on the first round', () => {
    const plan = planWorkSessions([
      user,
      round('', 2),
      round('', 1),
      round('', 2),
      round('Done.', 0),
    ])
    expect([...plan.owners]).toEqual([[1, [1, 2, 3]]])
    expect([...plan.absorbed]).toEqual([2, 3])
  })

  it('keeps the live empty tail in the session so its row stays running', () => {
    const plan = planWorkSessions([user, round('', 1), round('', 0)])
    expect(plan.owners.get(1)).toEqual([1, 2])
    expect(plan.absorbed.has(2)).toBe(true)
  })

  it('starts a new session after prose', () => {
    const plan = planWorkSessions([user, round('', 1), round('Now the tables.', 2), round('', 1)])
    expect([...plan.owners]).toEqual([
      [1, [1]],
      [2, [2, 3]],
    ])
  })

  it('does not carry a session across a user message', () => {
    const plan = planWorkSessions([user, round('', 1), user, round('', 1)])
    expect([...plan.owners]).toEqual([
      [1, [1]],
      [3, [3]],
    ])
    expect(plan.absorbed.size).toBe(0)
  })

  it('leaves a reply without steps alone', () => {
    const plan = planWorkSessions([user, round('', 0), round('Hello.', 0)])
    expect(plan.owners.size).toBe(0)
    expect(plan.absorbed.size).toBe(0)
  })
})
