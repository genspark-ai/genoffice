import { Extension } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import { TRACK_AUTHOR, TRACK_IGNORE, activeTracking } from './revisions'
import { joinTablesAt, joinableTables } from './table-ops'

const key = new PluginKey('tableJoin')

/** a root edit of the user's own: not undo/redo, a load, an AI edit or revision bookkeeping */
function userEdit(tr: Transaction): boolean {
  const ops = tr.getMeta('docsOps') as { source?: string } | undefined
  return (
    !tr.getMeta('history$') &&
    !(ops && ops.source !== 'ui') &&
    !tr.getMeta(TRACK_AUTHOR) &&
    !tr.getMeta(TRACK_IGNORE) &&
    tr.getMeta('addToHistory') !== false
  )
}

/** positions in the final doc of every table now directly followed by another table, near the edits */
function seams(trs: readonly Transaction[], doc: PmNode): Set<number> {
  const found = new Set<number>()
  const look = (pos: number) => {
    const $pos = doc.resolve(Math.min(pos, doc.content.size))
    for (let depth = $pos.depth; depth >= 0; depth--) {
      const parent = $pos.node(depth)
      const index = $pos.index(depth)
      for (const i of [index - 1, index]) {
        if (i < 0 || i + 1 >= parent.childCount) continue
        if (joinableTables(parent.child(i), parent.child(i + 1)))
          found.add($pos.posAtIndex(i, depth))
      }
    }
  }
  trs.forEach((tr, t) => {
    tr.steps.forEach((step, s) => {
      step.getMap().forEach((_from, _to, from, to) => {
        for (const [pos, assoc] of [
          [from, -1],
          [to, 1],
        ]) {
          let at = tr.mapping.slice(s + 1).map(pos, assoc)
          for (let i = t + 1; i < trs.length; i++) at = trs[i]!.mapping.map(at, assoc)
          look(at)
        }
      })
    })
  })
  return found
}

/** both tables stood in `oldDoc` untouched, as siblings with more than tables between them */
function wereApart(
  trs: readonly Transaction[],
  oldDoc: PmNode,
  pos: number,
  upper: PmNode,
  lower: PmNode,
): boolean {
  let at = pos
  for (let i = trs.length - 1; i >= 0; i--) at = trs[i]!.mapping.invert().map(at, -1)
  if (at >= oldDoc.content.size || oldDoc.nodeAt(at) !== upper) return false
  const $upper = oldDoc.resolve(at)
  const parent = $upper.parent
  let apart = false
  for (let i = $upper.index() + 1; i < parent.childCount; i++) {
    const node = parent.child(i)
    if (node === lower) return apart
    if (node.type !== upper.type) apart = true
  }
  return false
}

/**
 * Word has no command to join tables: two tables are apart only while a
 * paragraph stands between them, and deleting it makes the lower table's rows
 * rows of the upper one (genoffice#3312). Only the user's own removal joins:
 * tables a document already holds side by side are left as they came. With
 * Track Changes on the tables stay apart, the removal being a pending one.
 */
export const TableJoinExtension = Extension.create({
  name: 'tableJoin',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key,
        appendTransaction(trs, oldState: EditorState, newState: EditorState) {
          const roots = trs.filter((tr) => !tr.getMeta('appendedTransaction'))
          if (!roots.some((tr) => tr.docChanged) || !roots.every(userEdit)) return null
          if (activeTracking(newState)) return null
          const doc = newState.doc
          const joins = [...seams(trs, doc)]
            .filter((pos) => {
              const upper = doc.nodeAt(pos)!
              return wereApart(trs, oldState.doc, pos, upper, doc.nodeAt(pos + upper.nodeSize)!)
            })
            .sort((x, y) => y - x)
          if (joins.length === 0) return null
          const tr = newState.tr
          for (const pos of joins) joinTablesAt(tr, pos)
          return tr.docChanged ? tr : null
        },
      }),
    ]
  },
})
