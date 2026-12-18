import { Extension, type Editor } from '@tiptap/core'
import type { Node } from '@tiptap/pm/model'
import { Plugin, PluginKey, type Transaction } from '@tiptap/pm/state'
import { mapPictureRange } from '../editor/picture-layout'

interface Occurrences {
  documentId: string | null
  ids: Map<number, string>
}

const imageOccurrences = new PluginKey<Occurrences>('docsImageOccurrences')

function uniquePositions(doc: Node, candidates: Set<Node>): Map<Node, number | null> {
  const positions = new Map<Node, number | null>()
  doc.descendants((node, pos) => {
    if (candidates.has(node)) positions.set(node, positions.has(node) ? null : pos)
  })
  return positions
}

function mapOccurrences(entry: Occurrences, transaction: Transaction): Occurrences {
  if (!transaction.docChanged || entry.ids.size === 0) return entry
  const { before, doc } = transaction
  const ids = new Map<number, string>()
  const moved = new Map<Node, string>()
  for (const [pos, id] of entry.ids) {
    const node = before.nodeAt(pos)
    if (!node) continue
    const mapped = mapPictureRange(
      transaction,
      { from: pos, to: pos + node.nodeSize },
      node.type.name,
      true,
      0,
      transaction.steps.length,
      true,
    )
    const next = mapped && doc.nodeAt(mapped.from)
    if (mapped && next?.type.name === mapped.type && mapped.to - mapped.from === next.nodeSize) {
      ids.set(mapped.from, id)
    } else {
      moved.set(node, id)
    }
  }
  if (moved.size) {
    // A structural edit can move a node by deleting and reinserting the very same
    // immutable object. Only preserve that identity when both locations are unique.
    const candidates = new Set(moved.keys())
    const former = uniquePositions(before, candidates)
    for (const [node, pos] of uniquePositions(doc, candidates)) {
      if (pos != null && former.get(node) != null && !ids.has(pos)) ids.set(pos, moved.get(node)!)
    }
  }
  return { documentId: entry.documentId, ids }
}

export const ImageOccurrencesExtension = Extension.create({
  name: 'docsImageOccurrences',
  addProseMirrorPlugins() {
    return [
      new Plugin<Occurrences>({
        key: imageOccurrences,
        state: {
          init: () => ({ documentId: null, ids: new Map() }),
          // Map accepted steps before view updates can dispatch another transaction.
          apply: (transaction, entry) => mapOccurrences(entry, transaction),
        },
      }),
    ]
  },
})

export function imageOccurrenceId(
  editor: Editor,
  documentId: string,
  pos: number,
): string | undefined {
  const entry = imageOccurrences.getState(editor.state)
  if (!entry) return undefined
  if (entry.documentId !== documentId) {
    entry.documentId = documentId
    entry.ids.clear()
  }
  let id = entry.ids.get(pos)
  if (!id) {
    id = `image:${crypto.randomUUID()}`
    entry.ids.set(pos, id)
  }
  return id
}
