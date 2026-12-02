/**
 * Word breaks no line after a slash; Chromium does when a letter follows
 * (probe 2026-11-26).
 */
import { describe, expect, it } from 'vitest'
import { inlineRunsOf, inlineSegments } from '../src/renderer/text-layout/inline-segments'

const glue = (runs: Array<{ text: string }>) => {
  const text = runs.map((r) => r.text).join('')
  const out = inlineSegments({
    runs: inlineRunsOf(runs).runs,
    autospace: null,
    inheritedAscii: null,
    inheritedEa: null,
    wordWrap: true,
    balancedSpaces: false,
    justified: false,
    simsunGapLineHeight: null,
    lineMultiple: null,
  })
  return {
    glued: out.segments.filter((s) => s.cls === 'doc-nobreak').map((s) => text.slice(s.from, s.to)),
    joiners: out.joiners,
  }
}

describe('no break opportunity after a slash', () => {
  it('glues a slash to the letter behind it', () => {
    expect(glue([{ text: 'mmmm mmmm/nnnn' }])).toEqual({ glued: ['/n'], joiners: [] })
    expect(glue([{ text: 'aa/bb/\u00e9t' }]).glued).toEqual(['/b', '/\u00e9'])
  })

  it('puts a word joiner on a slash seam between two runs', () => {
    expect(glue([{ text: 'mmmm/' }, { text: 'nnnn' }])).toEqual({ glued: [], joiners: [5] })
  })

  it('leaves a slash before a space, a digit, another slash or the paragraph end alone', () => {
    for (const text of ['mmmm / nnnn', '01/02', 'mmmm//', 'mmmm/'])
      expect(glue([{ text }])).toEqual({ glued: [], joiners: [] })
  })
})
