import { describe, expect, it } from 'vitest'
import { actionFilePath, opensAsProgram } from '../src/main/action-file'

const posix = process.platform !== 'win32'

describe('where an Action Settings file link leads', () => {
  it.runIf(posix)('a file: URL is the path it names, whatever the deck', () => {
    expect(actionFilePath('file:///Users/me/Q%26A%20deck.pptx', null)).toBe(
      '/Users/me/Q&A deck.pptx',
    )
    expect(actionFilePath('file://localhost/tmp/a.docx', '/x/deck.pptx')).toBe('/tmp/a.docx')
  })

  it.runIf(posix)('a relative path is read beside the deck, and needs a saved deck', () => {
    expect(actionFilePath('notes/plan%20b.docx', '/Users/me/decks/q3.pptx')).toBe(
      '/Users/me/decks/notes/plan b.docx',
    )
    expect(actionFilePath('../other.pptx', '/Users/me/decks/q3.pptx')).toBe('/Users/me/other.pptx')
    expect(actionFilePath('other.pptx', null)).toBeNull()
    expect(actionFilePath('100%.xlsx', '/d/deck.pptx')).toBe('/d/100%.xlsx')
  })

  it('refuses another scheme, a remote host and an empty target', () => {
    for (const target of [
      'https://example.com/a.docx',
      'javascript:alert(1)',
      'smb://server/share/a.docx',
      'file://server/share/a.docx',
      '\\\\server\\share\\a.docx',
      '  ',
    ]) {
      expect(actionFilePath(target, '/d/deck.pptx'), target).toBeNull()
    }
  })

  it('tells a program or a script from a document', () => {
    for (const name of ['run.command', 'Setup.EXE', 'x.app', 'a.sh', 'm.scpt', 'go.webloc']) {
      expect(opensAsProgram(`/tmp/${name}`), name).toBe(true)
    }
    for (const name of ['a.docx', 'b.pdf', 'c.pptx', 'd.txt', 'noext']) {
      expect(opensAsProgram(`/tmp/${name}`), name).toBe(false)
    }
  })
})
