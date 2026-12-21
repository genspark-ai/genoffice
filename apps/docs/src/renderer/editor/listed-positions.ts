/**
 * Where a revision that a list shows stands in the document now.
 *
 * The lists of changes (Reviewing Pane, AI panel) are read from the document
 * on a throttle, so a click can land on a row that is a few edits old. Finding
 * the row's ranges again by what overlaps their old place can take a
 * neighbouring revision for them, or miss a short one that moved far. Every
 * step taken since a read is kept here instead, and a listed range is carried
 * through them: exact, however the text around it moved.
 */
import type { Editor } from '@tiptap/core'
import { Mapping } from '@tiptap/pm/transform'
import type { RevisionRange } from './revisions'

interface Read {
  /** the ranges read, by identity: the lists hold these same objects */
  ranges: WeakSet<RevisionRange>
  /** every step since */
  mapping: Mapping
}

/** A list may still show the read before last for a frame; a few are kept. */
const KEPT_READS = 3

const reads = new WeakMap<Editor, Read[]>()

/** The lists were just read from the editor's document: `ranges` are positions in it as it is now. */
export function listsRead(editor: Editor, ranges: readonly RevisionRange[]): void {
  let kept = reads.get(editor)
  if (!kept) {
    kept = []
    reads.set(editor, kept)
    editor.on('transaction', ({ transaction }) => {
      if (!transaction.docChanged) return
      for (const read of reads.get(editor) ?? []) read.mapping.appendMapping(transaction.mapping)
    })
  }
  kept.push({ ranges: new WeakSet(ranges), mapping: new Mapping() })
  if (kept.length > KEPT_READS) kept.shift()
}

/**
 * The listed range in the document as it is now. Text added at either end
 * stays outside it. A range no read holds (a caller that never registered
 * one) is returned as it is.
 */
export function listedRangeNow(editor: Editor, range: RevisionRange): { from: number; to: number } {
  const kept = reads.get(editor) ?? []
  for (let i = kept.length - 1; i >= 0; i--) {
    const read = kept[i]!
    if (!read.ranges.has(range)) continue
    return { from: read.mapping.map(range.from, 1), to: read.mapping.map(range.to, -1) }
  }
  return { from: range.from, to: range.to }
}
