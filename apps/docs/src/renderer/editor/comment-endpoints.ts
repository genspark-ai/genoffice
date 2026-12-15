import { Extension } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type EditorState } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import type { AnchorBlock } from './margin-annotations'

interface Endpoints {
  source?: AnchorBlock[]
  positions: Map<string, number>
}

const key = new PluginKey<Endpoints>('commentEndpoints')

function resolveEndpoints(
  doc: PmNode,
  positions: Map<string, number>,
  from = 0,
  to = doc.content.size,
): void {
  doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isTextblock) return
    const offsets = node.attrs.commentEndOffsets as Record<string, number> | null
    for (const [id, offset] of Object.entries(offsets ?? {})) {
      if (!positions.has(id)) positions.set(id, pos + 1 + offset)
    }
    // An empty paragraph has no run to carry boundary metadata. Its only
    // possible text endpoint is its content start, exactly offset zero.
    if (node.content.size === 0) {
      for (const id of (node.attrs.commentEnds as string[] | null) ?? []) {
        if (!positions.has(id)) positions.set(id, pos + 1)
      }
    }
  })
}

/** End offsets come from the actual Run-to-inline conversion. Transactions
 * then move screen-only positions without altering saved document markers. */
export const CommentEndpointsExtension = Extension.create({
  name: 'commentEndpoints',
  addProseMirrorPlugins() {
    return [
      new Plugin<Endpoints>({
        key,
        state: {
          init: (_, state) => {
            const positions = new Map<string, number>()
            resolveEndpoints(state.doc, positions)
            return { positions }
          },
          apply(tr, previous) {
            const seeded = tr.getMeta(key) as Endpoints | undefined
            if (seeded) return seeded
            if (!tr.docChanged) return previous
            const positions = new Map(
              [...previous.positions].map(([id, pos]) => [id, tr.mapping.map(pos, -1)]),
            )
            // Stored positions are already mapped. Only edited or newly
            // imported paragraphs can contribute an endpoint we have not seen.
            const start = tr.before.content.findDiffStart(tr.doc.content)
            if (start !== null) {
              const end = tr.before.content.findDiffEnd(tr.doc.content)?.b ?? start
              // Include the surviving paragraph at a split or deletion boundary.
              resolveEndpoints(
                tr.doc,
                positions,
                Math.max(0, start - 1),
                Math.min(tr.doc.content.size, Math.max(start, end) + 1),
              )
            }
            return { ...previous, positions }
          },
        },
      }),
    ]
  },
})

/** Reset on document replacement; layout refreshes retain mapped positions. */
export function commentEndpoints(
  view: EditorView,
  source: AnchorBlock[] | undefined,
): Map<string, number> {
  const previous = key.getState(view.state)
  if (!previous || previous.source === source) return previous?.positions ?? new Map()
  const positions = new Map<string, number>()
  resolveEndpoints(view.state.doc, positions)
  view.dispatch(view.state.tr.setMeta(key, { source, positions }).setMeta('addToHistory', false))
  return positions
}

const markedEnds = new WeakMap<PmNode, Map<string, number>>()

/** A marked range can appear in several page views. Its final source position
 * owns the margin card when the file has no explicit end marker to map. */
export function sourceCommentEndpoints(state: EditorState): ReadonlyMap<string, number> {
  const { doc, schema } = state
  let ends = markedEnds.get(doc)
  if (!ends) {
    ends = new Map()
    const collect = ends
    doc.descendants((node, pos) => {
      if (!node.isText) return
      const mark = schema.marks.comment?.isInSet(node.marks)
      if (!mark) return
      for (const id of String(mark.attrs.ids ?? '').split(' ')) {
        if (id) collect.set(id, pos + node.nodeSize)
      }
    })
    markedEnds.set(doc, ends)
  }
  const explicit = key.getState(state)?.positions
  return explicit?.size ? new Map([...ends, ...explicit]) : ends
}
