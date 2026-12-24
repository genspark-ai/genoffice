import { EventEmitter } from 'node:events'
import { PassThrough } from 'node:stream'
import type { ChildProcessWithoutNullStreams } from 'node:child_process'
import { describe, expect, it } from 'vitest'
import { createWindowsSpelling } from '../src/main/win-spelling'
import {
  languageWrites,
  languagesToAdd,
  mergedSuggestions,
  mergedVerdict,
  withLearnedWords,
} from '../src/shared/spell-verdict'

/** a helper that checks en-US itself and calls every word ending in "x" wrong */
function fakeHelper(answers = true, replyDelayMs = 0) {
  const requests: string[] = []
  const start = () => {
    const stdin = new PassThrough()
    const stdout = new PassThrough()
    const child = Object.assign(new EventEmitter(), { stdin, stdout, kill: () => undefined })
    let rest = ''
    stdin.on('data', (chunk: Buffer) => {
      rest += chunk.toString('utf8')
      const lines = rest.split('\n')
      rest = lines.pop() ?? ''
      for (const line of lines) {
        requests.push(line)
        if (!answers) continue
        const [id, op, tags, word] = line.split('\t')
        let reply = `${id}\t${word}1\t${word}2\n`
        if (op === 'langs')
          reply = `${id}\t${tags
            .split(',')
            .filter((t) => t === 'en-US')
            .join(',')}\n`
        else if (op === 'check')
          reply = word === 'throws' ? `${id}\n` : `${id}\t${word.endsWith('x') ? '1' : '0'}\n`
        if (replyDelayMs) setTimeout(() => stdout.write(reply), replyDelayMs * requests.length)
        else stdout.write(reply)
      }
    })
    return child as unknown as ChildProcessWithoutNullStreams
  }
  return { start, requests }
}

describe('a word is looked up in the languages Windows checks itself', () => {
  it('asks Windows about its own languages only, and says when a downloaded dictionary is on too', async () => {
    const helper = fakeHelper()
    const spelling = createWindowsSpelling(helper.start)
    expect(await spelling.verdicts(['en-US'], ['wordx', 'word'])).toEqual([
      { system: true, others: false },
      { system: false, others: false },
    ])
    expect(await spelling.verdicts(['en-US', 'de'], ['word'])).toEqual([
      { system: false, others: true },
    ])
    expect(await spelling.verdicts(['de'], ['wordx'])).toEqual([{ system: null, others: true }])
    expect(helper.requests.filter((r) => r.includes('\tcheck\t')).map((r) => r.slice(2))).toEqual([
      'check\ten-US\twordx',
      'check\ten-US\tword',
      'check\ten-US\tword',
    ])
    expect(await spelling.suggestions(['en-US', 'de'], 'wordx')).toEqual(['wordx1', 'wordx2'])
    expect(await spelling.suggestions(['de'], 'wordx')).toEqual([])
  })

  it('does not ask a language about a word in another script', async () => {
    const helper = fakeHelper()
    const spelling = createWindowsSpelling(helper.start)
    const cyrillic = '\u0433\u0440\u0435\u0448\u043a\u0430'
    expect(await spelling.verdicts(['en-US'], [cyrillic, '2026'])).toEqual([
      { system: null, others: false },
      { system: null, others: false },
    ])
    expect(await spelling.suggestions(['en-US'], cyrillic)).toEqual([])
    expect(await spelling.verdicts(['en-US', 'bg'], [cyrillic, 'wordx', '\u4e2d\u6587'])).toEqual([
      { system: null, others: true },
      { system: true, others: false },
      { system: null, others: false },
    ])
    expect(helper.requests.filter((r) => r.includes('check')).length).toBe(1)
    expect(languageWrites('bg', cyrillic)).toBe(true)
    expect(languageWrites('en-US', 'caf\u00e9')).toBe(true)
  })

  it('leaves the lookup to the caller when the helper is missing or silent', async () => {
    expect(await createWindowsSpelling(() => null).verdicts(['en-US'], ['wordx'])).toBeNull()
    const helper = fakeHelper(false)
    const silent = createWindowsSpelling(helper.start, { reply: 20, start: 20 })
    for (let i = 0; i < 5; i++) expect(await silent.verdicts(['en-US'], ['wordx'])).toBeNull()
    // a silent helper is started again a few times, then left alone
    expect(helper.requests.length).toBe(3)
  })

  it('waits for the next reply, so a long batch answered line by line is not cut off', async () => {
    const spelling = createWindowsSpelling(fakeHelper(true, 15).start, { reply: 60, start: 60 })
    const words = Array.from({ length: 12 }, (_, i) => `word${i}x`)
    const verdicts = await spelling.verdicts(['en-US'], words)
    expect(verdicts?.every((v) => v?.system === true)).toBe(true)
  })

  it('keeps the old lookup for a word whose check failed in the helper', async () => {
    const spelling = createWindowsSpelling(fakeHelper().start)
    expect(await spelling.verdicts(['en-US'], ['throws', 'word'])).toEqual([
      null,
      { system: false, others: false },
    ])
  })

  it('does not send a word that would break the line protocol', async () => {
    const helper = fakeHelper()
    const spelling = createWindowsSpelling(helper.start)
    expect(await spelling.verdicts(['en-US'], ['a\tbx'])).toEqual([{ system: null, others: false }])
    expect(helper.requests.some((r) => r.includes('check'))).toBe(false)
  })
})

describe('Windows and the downloaded dictionaries answer for one word', () => {
  const wrong = () => true
  const right = () => false
  it('keeps the old lookup when Windows could not be asked', () => {
    expect(mergedVerdict(null, wrong)).toBe(true)
    expect(mergedVerdict(null, right)).toBe(false)
  })
  it('takes Windows at its word when it checks every language', () => {
    expect(mergedVerdict({ system: true, others: false }, right)).toBe(true)
    expect(mergedVerdict({ system: false, others: false }, wrong)).toBe(false)
  })
  it('calls a word wrong only when both halves do', () => {
    expect(mergedVerdict({ system: true, others: true }, wrong)).toBe(true)
    expect(mergedVerdict({ system: true, others: true }, right)).toBe(false)
    expect(mergedVerdict({ system: false, others: true }, wrong)).toBe(false)
  })
  it('asks only the downloaded dictionaries when Windows checks none', () => {
    expect(mergedVerdict({ system: null, others: true }, wrong)).toBe(true)
    expect(mergedVerdict({ system: null, others: true }, right)).toBe(false)
  })
  it('calls a learned word right though Windows does not know it', () => {
    const wrong = { system: true, others: false }
    expect(withLearnedWords([wrong, wrong], ['Zorblatt', 'speling'], ['Zorblatt'])).toEqual([
      { system: false, others: false },
      wrong,
    ])
    expect(withLearnedWords(null, ['Zorblatt'], ['Zorblatt'])).toBeNull()
  })
  it('lists each suggestion once, Windows first', () => {
    expect(mergedSuggestions(['a', 'b'], ['b', 'c'])).toEqual(['a', 'b', 'c'])
    expect(mergedSuggestions(null, ['c'])).toEqual(['c'])
  })
})

describe('languages added in Windows get their dictionary', () => {
  const available = ['bg', 'de', 'de-DE', 'en-US', 'pt-BR']
  it('adds an exact tag, or the bare language, once', () => {
    expect(languagesToAdd(['en-US', 'bg-BG', 'zh-Hans-CN'], available, ['en-US'], [])).toEqual({
      add: ['bg'],
      offered: ['en-US', 'bg-BG', 'zh-Hans-CN'],
    })
  })
  it('does not bring back a language the user switched off', () => {
    expect(
      languagesToAdd(['en-US', 'bg-BG'], available, ['en-US'], ['en-US', 'bg-BG']).add,
    ).toEqual([])
  })
})
