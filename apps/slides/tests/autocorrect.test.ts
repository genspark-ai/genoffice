import { beforeEach, describe, expect, it } from 'vitest'
import {
  AUTOCORRECT_DEFAULTS,
  DEFAULT_EXCEPTIONS,
  DEFAULT_REPLACE_ENTRIES,
  autocorrectEdit,
  autocorrectExceptions,
  autocorrectPrefs,
  replaceEntries,
  setAutocorrectExceptions,
  setAutocorrectPrefs,
  setReplaceEntries,
  upsertEntry,
  type ReplaceEntry,
} from '../src/renderer/autocorrect'

const ALL = {
  replaceText: true,
  twoInitialCaps: true,
  capitalize: true,
  capitalizeDays: true,
  hyperlinks: true,
  smartQuotes: true,
}
const LIST: ReplaceEntry[] = [...DEFAULT_REPLACE_ENTRIES, ['teh', 'the'], ['acme', 'Acme Corp']]
const edit = (before: string, typed: string, prefs = ALL) =>
  autocorrectEdit(before, typed, prefs, LIST)

describe('autocorrectEdit', () => {
  it('replaces a symbol entry as its last character is typed', () => {
    expect(edit('Copyright (c', ')')).toEqual({ remove: 2, insert: '\u00a9' })
    expect(edit('wait..', '.')).toEqual({ remove: 2, insert: '\u2026' })
    expect(edit('a --', '>')).toEqual({ remove: 2, insert: '\u2192' })
  })

  it('replaces a word entry when the word ends, and only a whole word', () => {
    expect(edit('teh', ' ')).toEqual({ remove: 3, insert: 'the ' })
    expect(edit('see teh', '.')).toEqual({ remove: 3, insert: 'the.' })
    expect(edit('ateh', ' ')).toBeNull()
    expect(edit('te', 'h')).toBeNull()
  })

  it('fixes two initial capitals, capitalizes a day and the first letter of a sentence', () => {
    expect(edit('THe', ' ')).toEqual({ remove: 3, insert: 'The ' })
    expect(edit('IDs', ' ')).toBeNull()
    expect(edit('USA', ' ')).toBeNull()
    expect(edit('on monday', ',')).toEqual({ remove: 6, insert: 'Monday,' })
    expect(edit('', 'h')).toEqual({ remove: 0, insert: 'H' })
    expect(edit('Done. ', 'n')).toEqual({ remove: 0, insert: 'N' })
    expect(edit('see fig. ', 'n')).toBeNull()
    expect(edit('mid ', 'n')).toBeNull()
  })

  it('curls a typed quote by what stands before it', () => {
    expect(edit('', '"')).toEqual({ remove: 0, insert: '\u201c' })
    expect(edit('say ', '"')).toEqual({ remove: 0, insert: '\u201c' })
    expect(edit('say \u201chi', '"')).toEqual({ remove: 0, insert: '\u201d' })
    expect(edit('(', "'")).toEqual({ remove: 0, insert: '\u2018' })
    expect(edit('don', "'")).toEqual({ remove: 0, insert: '\u2019' })
  })

  it('links an address when the space after it is typed, the closing punctuation left out', () => {
    expect(edit('see https://example.com/a?b=1', ' ')).toEqual({
      remove: 0,
      insert: ' ',
      link: { length: 25, url: 'https://example.com/a?b=1' },
    })
    expect(edit('(www.example.com', ' ')).toBeNull()
    expect(edit('at www.example.com.', ' ')).toBeNull()
    expect(edit('at www.example.com', ' ')).toEqual({
      remove: 0,
      insert: ' ',
      link: { length: 15, url: 'http://www.example.com' },
    })
    expect(edit('at www.example.com', '.')).toBeNull()
    expect(edit('example.com', ' ')).toBeNull()
  })

  it('goes by the exception lists it is given', () => {
    const lists = { firstLetter: ['corp.'], initialCaps: ['THe'] }
    const withLists = (before: string, typed: string) =>
      autocorrectEdit(before, typed, ALL, LIST, lists)
    expect(withLists('THe', ' ')).toBeNull()
    expect(withLists('IDs', ' ')).toEqual({ remove: 3, insert: 'Ids ' })
    expect(withLists('Acme Corp. ', 'n')).toBeNull()
    expect(withLists('("Corp. ', 'n')).toBeNull()
    expect(withLists('see fig. ', 'n')).toEqual({ remove: 0, insert: 'N' })
  })

  it('does nothing for a rule that is off', () => {
    const off = {
      replaceText: false,
      twoInitialCaps: false,
      capitalize: false,
      capitalizeDays: false,
      hyperlinks: false,
      smartQuotes: false,
    }
    for (const [before, typed] of [
      ['say ', '"'],
      ['see www.example.com', ' '],
      ['(c', ')'],
      ['teh', ' '],
      ['THe', ' '],
      ['monday', ' '],
      ['', 'h'],
    ])
      expect(edit(before!, typed!, off)).toBeNull()
    expect(edit('', 'h', AUTOCORRECT_DEFAULTS)).toBeNull()
  })
})

describe('autocorrect storage', () => {
  beforeEach(() => localStorage.clear())

  it('starts from the defaults and keeps what the dialog sets', () => {
    expect(autocorrectPrefs()).toEqual(AUTOCORRECT_DEFAULTS)
    expect(replaceEntries()).toEqual(DEFAULT_REPLACE_ENTRIES)
    setAutocorrectPrefs({ ...AUTOCORRECT_DEFAULTS, capitalize: true })
    expect(autocorrectPrefs().capitalize).toBe(true)
  })

  it('reads and writes the exception lists the Docs dialog edits, beside its other lists', () => {
    expect(autocorrectExceptions()).toEqual(DEFAULT_EXCEPTIONS)
    localStorage.setItem(
      'aidocs.autocorrect.lists',
      JSON.stringify({ firstLetter: ['corp.'], replace: [['a', 'b']] }),
    )
    expect(autocorrectExceptions()).toEqual({
      firstLetter: ['corp.'],
      initialCaps: DEFAULT_EXCEPTIONS.initialCaps,
    })
    setAutocorrectExceptions({ firstLetter: ['corp.', 'est.'], initialCaps: [] })
    expect(JSON.parse(localStorage.getItem('aidocs.autocorrect.lists')!)).toEqual({
      firstLetter: ['corp.', 'est.'],
      initialCaps: [],
      replace: [['a', 'b']],
    })
  })

  it('shares the list with the Docs dialog and keeps the parts of it this dialog does not show', () => {
    localStorage.setItem(
      'aidocs.autocorrect.lists',
      JSON.stringify({ replace: [['sig', 'Best', '<b>Best</b>']], math: [['->', '\u2192']] }),
    )
    expect(replaceEntries()).toEqual([['sig', 'Best']])
    setReplaceEntries(upsertEntry(replaceEntries(), 'brb', 'be right back'))
    expect(JSON.parse(localStorage.getItem('aidocs.autocorrect.lists')!)).toEqual({
      replace: [
        ['brb', 'be right back'],
        ['sig', 'Best', '<b>Best</b>'],
      ],
      math: [['->', '\u2192']],
    })
  })
})
