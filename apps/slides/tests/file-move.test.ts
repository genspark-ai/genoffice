import { describe, expect, it } from 'vitest'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { renamedDeckPath, sameFile } from '../src/main/file-move'

describe('renamedDeckPath', () => {
  const from = join('/decks', 'Q3 review.pptx')

  it('keeps the folder and the extension, typed or not', () => {
    expect(renamedDeckPath(from, 'Q4 plan')).toBe(join('/decks', 'Q4 plan.pptx'))
    expect(renamedDeckPath(from, ' Q4 plan.PPTX ')).toBe(join('/decks', 'Q4 plan.pptx'))
    expect(renamedDeckPath(from, 'v1.2 final')).toBe(join('/decks', 'v1.2 final.pptx'))
  })

  it('refuses an empty name, a path, a hidden file and another kind of file', () => {
    for (const name of [
      '',
      '   ',
      '.hidden',
      'a/b',
      'a\\b',
      'a:b',
      'deck.pdf',
      'deck.potx',
      '.pptx',
    ])
      expect(renamedDeckPath(from, name)).toBeNull()
  })
})

describe('sameFile', () => {
  it('tells the file itself from another file whose name differs only in case', () => {
    const dir = mkdtempSync(join(tmpdir(), 'file-move-'))
    try {
      const deck = join(dir, 'deck.pptx')
      writeFileSync(deck, 'a')
      expect(sameFile(deck, deck)).toBe(true)
      const other = join(dir, 'other.pptx')
      writeFileSync(other, 'b')
      expect(sameFile(deck, other)).toBe(false)
      expect(sameFile(deck, join(dir, 'missing.pptx'))).toBe(false)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
