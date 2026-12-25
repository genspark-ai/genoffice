import { describe, expect, it, vi } from 'vitest'
import type { NoteInfo } from '@genoffice/docx-engine'
import { NoteMeasures } from '../src/renderer/editor/note-measures'

const note = (id: number): NoteInfo => ({ id: String(id), text: `note ${id}` })

describe('NoteMeasures', () => {
  it('measures only the note an edit replaced', () => {
    const measures = new NoteMeasures<string>()
    const measure = vi.fn((n: NoteInfo) => n.text)
    const all = (notes: NoteInfo[]) => notes.map((n) => measures.get(n, 'w=600', () => measure(n)))

    const notes = Array.from({ length: 300 }, (_, i) => note(i))
    all(notes)
    all(notes)
    expect(measure).toHaveBeenCalledTimes(300)

    // the text stays the same: only the formatting changed
    const edited = notes.map((n) => (n.id === '7' ? { ...n, richParas: [[{ text: n.text }]] } : n))
    all(edited)
    expect(measure).toHaveBeenCalledTimes(301)
    expect(measure).toHaveBeenLastCalledWith(edited[7])
  })

  it('measures again when what the result depends on changes', () => {
    const measures = new NoteMeasures<number>()
    const n = note(1)
    expect(measures.get(n, 'w=600', () => 1)).toBe(1)
    expect(measures.get(n, 'w=300', () => 2)).toBe(2)
    expect(measures.get(n, 'w=600', () => 3)).toBe(1)
    expect(measures.get(undefined, 'w=600', () => 4)).toBe(4)
  })
})
