import { describe, it, expect } from 'vitest'
import { diffTexts, formatUnifiedDiff, formatFromPath, extractText } from '../src/index'

describe('formatFromPath', () => {
  it('maps known extensions', () => {
    expect(formatFromPath('/a/b.docx')).toBe('docx')
    expect(formatFromPath('/a/b.pptx')).toBe('pptx')
    expect(formatFromPath('/a/b.xlsx')).toBe('xlsx')
    expect(formatFromPath('/a/b.pdf')).toBe('pdf')
    expect(formatFromPath('/a/b.md')).toBe('md')
    expect(formatFromPath('/a/b.html')).toBe('html')
    expect(formatFromPath('/a/b.whiteboard')).toBe('whiteboard')
  })
  it('falls back to text for unknown extensions', () => {
    expect(formatFromPath('/a/b.xyz')).toBe('text')
    expect(formatFromPath('/a/noext')).toBe('text')
  })
  it('is case-insensitive', () => {
    expect(formatFromPath('/a/B.DOCX')).toBe('docx')
  })
})

describe('diffTexts', () => {
  it('reports equal for identical texts', () => {
    const diff = diffTexts('hello\nworld', 'hello\nworld')
    expect(diff.equal).toBe(true)
    expect(diff.hunks).toHaveLength(0)
  })

  it('detects a single added line', () => {
    const diff = diffTexts('a\nb', 'a\nb\nc')
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(1)
    expect(diff.removedCount).toBe(0)
    const allLines = diff.hunks.flatMap((h) => h.lines)
    const added = allLines.filter((l) => l.kind === 'add')
    expect(added).toHaveLength(1)
    expect(added[0]!.text).toBe('c')
    expect(added[0]!.newLine).toBe(3)
  })

  it('detects a single removed line', () => {
    const diff = diffTexts('a\nb\nc', 'a\nc')
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(0)
    expect(diff.removedCount).toBe(1)
    const allLines = diff.hunks.flatMap((h) => h.lines)
    const removed = allLines.filter((l) => l.kind === 'del')
    expect(removed).toHaveLength(1)
    expect(removed[0]!.text).toBe('b')
    expect(removed[0]!.oldLine).toBe(2)
  })

  it('detects a changed line with word-level highlighting', () => {
    const diff = diffTexts('the quick brown fox', 'the quick red fox')
    expect(diff.equal).toBe(false)
    const allLines = diff.hunks.flatMap((h) => h.lines)
    const del = allLines.find((l) => l.kind === 'del')
    const add = allLines.find((l) => l.kind === 'add')
    expect(del).toBeDefined()
    expect(add).toBeDefined()
    // word-level: "brown" removed, "red" added, "the quick" and "fox" kept
    expect(del!.words).toBeDefined()
    const delWords = del!.words!.filter((w) => w.kind === 'del').map((w) => w.text.trim())
    expect(delWords).toContain('brown')
    const addWords = add!.words!.filter((w) => w.kind === 'add').map((w) => w.text.trim())
    expect(addWords).toContain('red')
  })

  it('produces multiple hunks for distant changes', () => {
    const oldText = Array.from({ length: 20 }, (_, i) => `line${i}`).join('\n')
    const newText = oldText
      .split('\n')
      .map((l, i) => (i === 2 ? 'CHANGED_A' : i === 17 ? 'CHANGED_B' : l))
      .join('\n')
    const diff = diffTexts(oldText, newText)
    expect(diff.hunks.length).toBeGreaterThanOrEqual(2)
  })

  it('handles empty old text (all added)', () => {
    const diff = diffTexts('', 'new content')
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(1)
    expect(diff.removedCount).toBe(0)
  })

  it('handles empty new text (all removed)', () => {
    const diff = diffTexts('old content', '')
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(0)
    expect(diff.removedCount).toBe(1)
  })

  it('truncates when the changed middle exceeds the line cap', () => {
    const oldBig = Array.from({ length: 12000 }, (_, i) => `old-${i}`).join('\n')
    const newBig = Array.from({ length: 12000 }, (_, i) => `new-${i}`).join('\n')
    const diff = diffTexts(oldBig, newBig)
    expect(diff.truncated).toBe(true)
    expect(diff.hunks).toHaveLength(0)
  })

  it('reports a large pure reorder as changed lines, not 0/0', () => {
    const first = Array.from({ length: 6000 }, (_, i) => `head-${i}`)
    const second = Array.from({ length: 6000 }, (_, i) => `tail-${i}`)
    const diff = diffTexts([...first, ...second].join('\n'), [...second, ...first].join('\n'))
    expect(diff.truncated).toBe(true)
    expect(diff.equal).toBe(false)
    // the longest in-order run is one half; the other half is reported changed
    expect(diff.addedCount).toBe(6000)
    expect(diff.removedCount).toBe(6000)
  })

  it('diffs two far-apart edits on a 12k-line document without the quadratic table', () => {
    const lines = Array.from({ length: 12000 }, (_, i) => `line-${i}`)
    const edited = [...lines]
    edited[5] = 'EDIT-ONE'
    edited[11995] = 'EDIT-TWO'
    const diff = diffTexts(lines.join('\n'), edited.join('\n'), {
      ignoreTrailingNumbers: true,
    })
    // Myers walks the six differing lines, not the 12k-line middle
    expect(diff.truncated).toBeUndefined()
    expect(diff.addedCount).toBe(2)
    expect(diff.removedCount).toBe(2)
    const changed = diff.hunks.flatMap((h) => h.lines).filter((l) => l.kind !== 'same')
    expect(changed.map((l) => l.text)).toContain('EDIT-ONE')
    expect(changed.map((l) => l.text)).toContain('EDIT-TWO')
  })

  it('the wholesale report counts the changed lines, not the file', () => {
    // ~5900 differing lines with untouched lines at both ends: past the Myers
    // edit budget and the cell cap the line diff is skipped, but the counts
    // must not claim the whole file changed
    const lines = Array.from({ length: 12000 }, (_, i) => `line-${i}`)
    const edited = [...lines]
    for (let i = 100; i < 6000; i++) edited[i] = `EDITED LINE ${i}`
    edited[11995] = 'EDIT-TAIL'
    const diff = diffTexts(lines.join('\n'), edited.join('\n'), {
      ignoreTrailingNumbers: true,
    })
    expect(diff.truncated).toBe(true)
    expect(diff.hunks).toHaveLength(0)
    expect(diff.addedCount).toBe(5901)
    expect(diff.removedCount).toBe(5901)
  })

  it('diffs edits spread across a long document (the range cap misjudged them)', () => {
    const lines = Array.from({ length: 8600 }, (_, i) => `line-${i}`)
    const edited = [...lines]
    edited[10] = 'EDIT-AT-BEGINNING'
    edited[4300] = 'EDIT-IN-THE-MIDDLE'
    edited[8590] = 'EDIT-AT-THE-END'
    const diff = diffTexts(lines.join('\n'), edited.join('\n'), {
      ignoreTrailingNumbers: true,
    })
    // the middle spans ~8600 lines, but only three differ: no wholesale report
    expect(diff.truncated).toBeUndefined()
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(3)
    expect(diff.removedCount).toBe(3)
    expect(diff.hunks).toHaveLength(3)
    const texts = diff.hunks.flatMap((h) =>
      h.lines.filter((l) => l.kind !== 'same').map((l) => l.text),
    )
    expect(texts).toContain('EDIT-AT-BEGINNING')
    expect(texts).toContain('EDIT-IN-THE-MIDDLE')
    expect(texts).toContain('EDIT-AT-THE-END')
  })

  it('diffs a one-line change in a huge document quickly (common prefix/suffix trimmed)', () => {
    const lines = Array.from({ length: 8000 }, (_, i) => `line-${i}`)
    const oldText = lines.join('\n')
    const lines2 = [...lines]
    lines2[4000] = 'CHANGED-IN-THE-MIDDLE'
    const diff = diffTexts(oldText, lines2.join('\n'))
    expect(diff.truncated).toBeUndefined()
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(1)
    expect(diff.removedCount).toBe(1)
    const changed = diff.hunks.flatMap((h) => h.lines).filter((l) => l.kind !== 'same')
    expect(changed.map((l) => l.text)).toContain('CHANGED-IN-THE-MIDDLE')
    // line numbers stay absolute (prefix offset applied)
    const add = changed.find((l) => l.kind === 'add')!
    expect(add.newLine).toBe(4001)
    const del = changed.find((l) => l.kind === 'del')!
    expect(del.oldLine).toBe(4001)
  })

  it('preserves line numbers correctly across hunks', () => {
    const oldText = 'a\nb\nc\nd\ne'
    const newText = 'a\nb\nC\nD\ne'
    const diff = diffTexts(oldText, newText)
    const allLines = diff.hunks.flatMap((h) => h.lines)
    const sameLines = allLines.filter((l) => l.kind === 'same')
    // 'a' and 'e' should be unchanged with correct line numbers
    const aLine = sameLines.find((l) => l.text === 'a')
    const eLine = sameLines.find((l) => l.text === 'e')
    expect(aLine?.oldLine).toBe(1)
    expect(aLine?.newLine).toBe(1)
    expect(eLine?.oldLine).toBe(5)
    expect(eLine?.newLine).toBe(5)
  })
})

describe('diffTexts with ignoreTrailingNumbers (versions comparisons)', () => {
  it('drops trailing-number-only changes (the TOC page renumbering)', () => {
    const oldText = '3.3.4\tШкаф отбора напряжения\t21\n4.1.6\tУставки по времени\t38'
    const newText = '3.3.4\tШкаф отбора напряжения\t22\n4.1.6\tУставки по времени\t40'
    expect(diffTexts(oldText, newText).equal).toBe(false)
    const diff = diffTexts(oldText, newText, { ignoreTrailingNumbers: true })
    expect(diff.equal).toBe(true)
    expect(diff.addedCount).toBe(0)
    expect(diff.removedCount).toBe(0)
  })

  it('keeps the real edit when it sits among trailing-number noise', () => {
    const oldText = '3.3.4\tШкаф\t21\nБНН | – | блокировка;\n4.1.6\tУставки\t38'
    const newText = '3.3.4\tШкаф\t22\nБННX | – | блокировка;\n4.1.6\tУставки\t40'
    const diff = diffTexts(oldText, newText, { ignoreTrailingNumbers: true })
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(1)
    expect(diff.removedCount).toBe(1)
    const changed = diff.hunks.flatMap((h) => h.lines).filter((l) => l.kind !== 'same')
    expect(changed.map((l) => l.text)).toContain('БННX | – | блокировка;')
  })

  it('emits original text, not the normalized comparison key', () => {
    const diff = diffTexts('x\ty\t21\nz', 'x\ty\t22\nz\nq', { ignoreTrailingNumbers: true })
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(1)
    expect(diff.removedCount).toBe(0)
    const lines = diff.hunks.flatMap((h) => h.lines)
    const add = lines.find((l) => l.kind === 'add')
    expect(add?.text).toBe('q')
    // the context line keeps the old side's ORIGINAL text, not the 'x\ty\t#' key
    const same = lines.find((l) => l.kind === 'same')
    expect(same?.text).toBe('x\ty\t21')
  })

  it('hides a trailing-number-only edit by design', () => {
    expect(diffTexts('итого 21', 'итого 22', { ignoreTrailingNumbers: true }).equal).toBe(true)
  })

  it('keeps numbered identifiers and bare numbers apart', () => {
    // no whitespace before the trailing digits: a value of its own, not a TOC page number
    expect(diffTexts('line-5', 'line-6', { ignoreTrailingNumbers: true }).equal).toBe(false)
    expect(diffTexts('Section1', 'Section2', { ignoreTrailingNumbers: true }).equal).toBe(false)
    expect(diffTexts('123', '456', { ignoreTrailingNumbers: true }).equal).toBe(false)
  })

  it('keeps the whole-line highlight when a line is too long for the word table', () => {
    const base = 'w '.repeat(3000)
    const diff = diffTexts(`${base}old`, `${base}new`, { ignoreTrailingNumbers: true })
    expect(diff.equal).toBe(false)
    const changed = diff.hunks.flatMap((h) => h.lines).filter((l) => l.kind !== 'same')
    expect(changed).toHaveLength(2)
    for (const line of changed) expect(line.words).toBeUndefined()
  })

  it('leaves the default comparison unchanged', () => {
    const diff = diffTexts('a\t21', 'a\t22')
    expect(diff.equal).toBe(false)
    expect(diff.addedCount).toBe(1)
    expect(diff.removedCount).toBe(1)
  })
})

describe('formatUnifiedDiff', () => {
  it('returns empty string for equal texts', () => {
    expect(formatUnifiedDiff(diffTexts('same', 'same'))).toBe('')
  })

  it('produces git-style output', () => {
    const diff = diffTexts('a\nb', 'a\nB')
    const out = formatUnifiedDiff(diff)
    expect(out).toContain('--- a/old')
    expect(out).toContain('+++ b/new')
    expect(out).toContain('@@')
    expect(out).toContain('-b')
    expect(out).toContain('+B')
  })

  it('handles truncated diff', () => {
    const oldBig = Array.from({ length: 12000 }, (_, i) => `old-${i}`).join('\n')
    const newBig = Array.from({ length: 12000 }, (_, i) => `new-${i}`).join('\n')
    const diff = diffTexts(oldBig, newBig)
    const out = formatUnifiedDiff(diff)
    expect(out).toContain('wholesale change')
  })
})

describe('extractText', () => {
  it('decodes plain text', async () => {
    const bytes = new TextEncoder().encode('hello world')
    const text = await extractText(bytes, 'text')
    expect(text).toBe('hello world')
  })

  it('strips BOM', async () => {
    const bytes = new TextEncoder().encode('\uFEFFhello')
    const text = await extractText(bytes, 'text')
    expect(text).toBe('hello')
  })

  it('decodes markdown as text', async () => {
    const bytes = new TextEncoder().encode('# Title\n\nContent')
    const text = await extractText(bytes, 'md')
    expect(text).toBe('# Title\n\nContent')
  })
})
