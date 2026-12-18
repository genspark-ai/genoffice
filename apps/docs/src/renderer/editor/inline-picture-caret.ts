import type { Node, ResolvedPos } from '@tiptap/pm/model'
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'

function isBodyPicture(node: Node | null): node is Node {
  return (
    node?.type.name === 'docInlineImage' &&
    node.attrs.bodyPicture === true &&
    !node.attrs.wrap &&
    !node.attrs.rule
  )
}

function pictureLine(node: Node): boolean {
  return node.isTextblock && node.childCount > 0 && node.content.content.every(isBodyPicture)
}

function pictureAt(view: EditorView, pos: number) {
  const dom = view.nodeDOM(pos)
  if (!(dom instanceof HTMLElement)) return null
  return dom.querySelector<HTMLElement>(':scope > [data-body-picture="1"]') ?? dom
}

function lineAtClick($hit: ResolvedPos, view: EditorView, target: HTMLElement) {
  // A click in the margin may resolve at the boundary between blocks.
  const direct = $hit.depth === 1 && pictureLine($hit.parent) ? $hit.before() : null
  if (direct !== null) return [direct]
  const container = target.closest('.doc-p-pic')
  if (container && view.dom.contains(container)) return [view.posAtDOM(container, 0) - 1]
  if ($hit.depth !== 0) return []
  return [
    ...($hit.nodeBefore && pictureLine($hit.nodeBefore)
      ? [$hit.pos - $hit.nodeBefore.nodeSize]
      : []),
    ...($hit.nodeAfter && pictureLine($hit.nodeAfter) ? [$hit.pos] : []),
  ]
}

function clickPictureLine(view: EditorView, hit: number, event: MouseEvent): boolean {
  const target = event.target
  if (
    !view.editable ||
    view.composing ||
    event.button !== 0 ||
    event.shiftKey ||
    event.metaKey ||
    event.ctrlKey ||
    event.altKey ||
    !(target instanceof HTMLElement) ||
    target.closest('.doc-inline-pic')
  )
    return false
  const { doc } = view.state
  const { clientX: x, clientY: y } = event
  let position: number | undefined
  let nearest = Infinity
  for (const line of lineAtClick(doc.resolve(hit), view, target)) {
    const paragraph = doc.nodeAt(line)
    const dom = view.nodeDOM(line)
    if (!paragraph || !pictureLine(paragraph) || !(dom instanceof HTMLElement)) continue
    const rtl = getComputedStyle(dom).direction === 'rtl'
    paragraph.forEach((child, offset) => {
      const from = line + 1 + offset
      const picture = pictureAt(view, from)
      const box = picture?.getBoundingClientRect()
      if (!box?.width || y < box.top || y >= box.bottom || (x >= box.left && x <= box.right)) return
      const distance = Math.min(Math.abs(x - box.left), Math.abs(x - box.right))
      if (distance >= nearest) return
      const right = x >= box.right
      position = right !== rtl ? from + child.nodeSize : from
      nearest = distance
    })
  }
  if (position === undefined) return false
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(doc, position)).setMeta('pointer', true),
  )
  view.focus()
  const { $head } = view.state.selection
  if ($head.depth === 1) {
    const paragraph = view.nodeDOM($head.before())
    if (paragraph instanceof HTMLElement) {
      paragraph.querySelector('.doc-picture-caret > span')?.scrollIntoView({
        block: 'nearest',
        inline: 'nearest',
      })
    }
  }
  return true
}

function pictureBoundary(selection: TextSelection) {
  const { $head } = selection
  if (!selection.empty || $head.depth !== 1 || !pictureLine($head.parent)) return
  const before = $head.nodeBefore
  const after = $head.nodeAfter
  if (isBodyPicture(before)) return { picture: $head.pos - before.nodeSize, trailing: true }
  if (isBodyPicture(after)) return { picture: $head.pos, trailing: false }
}

export const inlinePictureCaretKey = new PluginKey('inlinePictureCaret')

/** A picture-only line still needs text insertion boundaries around its inline atoms. */
export function inlinePictureCaretPlugin(enabled: () => boolean = () => true): Plugin {
  return new Plugin({
    key: inlinePictureCaretKey,
    props: {
      handleClick: clickPictureLine,
      decorations(state) {
        if (!enabled()) return null
        const { selection } = state
        if (!(selection instanceof TextSelection) || !pictureBoundary(selection)) return null
        const { $head } = selection
        return DecorationSet.create(state.doc, [
          Decoration.node($head.before(), $head.after(), { class: 'doc-picture-caret-line' }),
          Decoration.widget(
            $head.pos,
            (view) => {
              const slot = view.dom.ownerDocument.createElement('span')
              slot.className = 'doc-picture-caret'
              slot.setAttribute('aria-hidden', 'true')
              slot.append(view.dom.ownerDocument.createElement('span'))
              return slot
            },
            { key: 'picture-caret', side: -1, ignoreSelection: true },
          ),
        ])
      },
    },
    view() {
      return {
        update(view) {
          const { selection } = view.state
          if (!(selection instanceof TextSelection)) return
          const boundary = pictureBoundary(selection)
          if (!boundary) return
          const paragraph = view.nodeDOM(selection.$head.before())
          if (!(paragraph instanceof HTMLElement)) return
          const slot = paragraph.querySelector<HTMLElement>('.doc-picture-caret')
          const picture = pictureAt(view, boundary.picture)
          if (!slot || !picture) return
          const rect = picture.getBoundingClientRect()
          const caret = slot.getBoundingClientRect()
          const rtl = getComputedStyle(paragraph).direction === 'rtl'
          // The browser lays out the slot in the same flow as a text run. If it
          // wraps, its zero-height baseline is the start of the untyped line.
          const wrapped = boundary.trailing
            ? rtl
              ? caret.right > rect.left + 0.5
              : caret.left < rect.right - 0.5
            : caret.top <= rect.top + 0.5
          slot.classList.toggle('doc-picture-caret-wrapped', wrapped)
        },
      }
    },
  })
}
