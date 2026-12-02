import { describe, expect, it } from 'vitest'
import {
  baseForms,
  lookupIn,
  lookupSynonyms,
  matchCase,
  parseThesaurus,
} from '../src/renderer/thesaurus'

const SAMPLE = ['# note', 'a big,large', 'n run,test,trial', 'v run,operate', 'a happy,glad'].join(
  '\n',
)

describe('thesaurus', () => {
  it('reads the sets and lists the senses of a word by part of speech, the word itself left out', () => {
    const thesaurus = parseThesaurus(SAMPLE)
    expect(thesaurus.sets).toHaveLength(4)
    expect(lookupIn(thesaurus, 'run')).toEqual([
      { pos: 'n', words: ['test', 'trial'] },
      { pos: 'v', words: ['operate'] },
    ])
    expect(lookupIn(thesaurus, 'Large ')).toEqual([{ pos: 'a', words: ['big'] }])
    expect(lookupIn(thesaurus, 'zzz')).toEqual([])
  })

  it('falls back to the base form of an inflected word', () => {
    expect(baseForms('running')).toEqual(expect.arrayContaining(['running', 'run']))
    expect(baseForms('tries')).toContain('try')
    expect(baseForms('bigger')).toContain('big')
    const thesaurus = parseThesaurus(SAMPLE)
    expect(lookupIn(thesaurus, 'running')[0]).toEqual({ pos: 'n', words: ['test', 'trial'] })
    expect(lookupIn(thesaurus, 'happily')).toEqual([])
  })

  it('gives the replacement the casing of the word it replaces', () => {
    expect(matchCase('Big', 'large')).toBe('Large')
    expect(matchCase('BIG', 'large')).toBe('LARGE')
    expect(matchCase('big', 'large')).toBe('large')
  })

  it('looks a word up in the word list shipped with the app', async () => {
    const senses = await lookupSynonyms('quick')
    expect(senses.length).toBeGreaterThan(0)
    expect(senses.flatMap((s) => s.words)).toContain('fast')
    expect(await lookupSynonyms('\u4f60\u597d')).toEqual([])
  })
})
