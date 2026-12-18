// Modified for ForaOffice: existing object gestures address the pressed drawing child.
import { displayedCanvasScale } from '../canvas-scale'
import { Plugin } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { selectBoxAt } from './selected-box'
import { drawingLineSize } from './drawing-line'
import { createDragGuide } from './drag-guide'
import { captureDragScroll, trackMouseGesture } from './mouse-gesture'
import { COMMIT_GEOMETRY, HOLD_GEOMETRY_PAINT } from './geometry-edit'
import {
  DRAWING_EMU_PER_PX,
  DRAWING_GROUP_TRANSLATIONS,
  drawingGroupTranslations,
} from './drawing-group'
import type { FloatingObjectDragDocument } from './extensions'

export function drawingChildInteraction(document?: FloatingObjectDragDocument): Plugin {
  let cancelActive: (() => void) | null = null
  return new Plugin({
    view: () => ({
      update: (view, previous) => {
        // A new page packet can recreate an equal bounded document while a
        // following gesture is active. Only a real edit invalidates its target.
        if (!view.state.doc.eq(previous.doc) || !view.editable) cancelActive?.()
      },
      destroy: () => cancelActive?.(),
    }),
    props: {
      handleDOMEvents: {
        mousedown(view, event) {
          if (event.button !== 0 || event.detail >= 2 || !view.editable) return false
          const target = event.target as HTMLElement
          const handle = target.closest<HTMLElement>('.doc-move-handle[data-drawing-group]')
          const rotator = target.closest<HTMLElement>('.box-rotator')
          const el = rotator?.querySelector<HTMLElement>('.doc-textbox')
          const wrapper = (handle ?? rotator)?.closest<HTMLElement>('.doc-protected')
          if (!wrapper || wrapper.classList.contains('doc-content-editing')) return false
          const pos = view.posAtDOM(wrapper, 0, -1)
          const node = view.state.doc.nodeAt(pos)
          const boxes = node?.attrs.textboxes as TextboxDisplay[] | null
          if (!boxes || view.nodeDOM(pos) !== wrapper) return false
          const elements = Array.from(wrapper.querySelectorAll<HTMLElement>('.doc-textbox'))
          if (handle) {
            cancelActive?.()
            cancelActive = dragDrawingGroup(
              view,
              event,
              wrapper,
              pos,
              boxes,
              elements,
              Number(handle.dataset.drawingGroup),
              document,
            )
            return !!cancelActive
          }
          if (!el || !rotator) return false
          const index = elements.indexOf(el)
          if (index < 0 || !boxes[index].drawingSource?.grouped) return false
          cancelActive?.()
          const box = boxes[index]
          const resize = target.classList.contains('box-resize-handle')
          const rotate = target.classList.contains('box-rotate-handle')
          event.preventDefault()
          event.stopPropagation()
          view.dispatch(selectBoxAt(view.state.tr, pos, index))
          view.focus()
          const gestureDoc = view.state.doc
          const sourceDoc = document?.readState().doc
          const currentGesture = () =>
            view.editable &&
            view.dom.contains(wrapper) &&
            view.state.doc.eq(gestureDoc) &&
            document?.readState().doc === sourceDoc
          const zoomEl = wrapper.closest<HTMLElement>('.doc-zoom')
          const zoom = displayedCanvasScale(zoomEl)
          const x = event.clientX
          const y = event.clientY
          const rect = el.getBoundingClientRect()
          const angle = (e: MouseEvent) =>
            (Math.atan2(
              e.clientY - rect.top - rect.height / 2,
              e.clientX - rect.left - rect.width / 2,
            ) *
              180) /
            Math.PI
          const startAngle = angle(event)
          const transform = rotator.style.transform
          const guide = resize
            ? createDragGuide(
                el.ownerDocument,
                'outline',
                rect.left,
                rect.top,
                rect.width,
                rect.height,
              )
            : null
          let changed = false
          let patch: Partial<TextboxDisplay> = {}
          const onMove = (e: MouseEvent) => {
            if (!currentGesture()) {
              cancelActive?.()
              return
            }
            const dx = (e.clientX - x) / zoom
            const dy = (e.clientY - y) / zoom
            if (!changed && Math.hypot(dx, dy) < 3) return
            changed = true
            if (rotate) {
              let deg = ((Math.round((box.rotDeg ?? 0) + angle(e) - startAngle) % 360) + 360) % 360
              if (e.shiftKey) deg = (Math.round(deg / 15) * 15) % 360
              patch = { rotDeg: deg }
              rotator.style.transform = `rotate(${deg}deg)`
            } else if (resize) {
              const rad = ((box.rotDeg ?? 0) * Math.PI) / 180
              const localX = dx * Math.cos(rad) + dy * Math.sin(rad)
              const localY = -dx * Math.sin(rad) + dy * Math.cos(rad)
              const w = box.widthPx === 0 ? 0 : Math.max(8, (box.widthPx ?? 189) + localX)
              const h = box.heightPx === 0 ? 0 : Math.max(8, (box.heightPx ?? 113) + localY)
              if (box.picture && box.widthPx && box.heightPx) {
                const { widthPx, heightPx } = box
                const diagonal =
                  (widthPx * localX + heightPx * localY) / (widthPx ** 2 + heightPx ** 2)
                const scale = Math.max(8 / Math.min(widthPx, heightPx), 1 + diagonal)
                patch = {
                  widthPx: widthPx * scale,
                  heightPx: heightPx * scale,
                  minHeightPx: heightPx * scale,
                }
              } else patch = { widthPx: w, heightPx: h, minHeightPx: h }
              const size = box.lineStyle
                ? drawingLineSize({ ...box, ...patch })
                : { w: patch.widthPx!, h: patch.heightPx! }
              guide?.show(0, 0, Math.max(8, size.w) * zoom, Math.max(8, size.h) * zoom)
            } else {
              patch = {
                offsetXEmu: (box.offsetXEmu ?? 0) + Math.round(dx * DRAWING_EMU_PER_PX),
                offsetYEmu: (box.offsetYEmu ?? 0) + Math.round(dy * DRAWING_EMU_PER_PX),
              }
              rotator.style.transform = `translate(${dx}px,${dy}px) ${transform}`
            }
          }
          const onUp = (e: MouseEvent) => {
            if (!currentGesture()) return cleanup()
            onMove(e)
            cleanup()
            if (!changed) return
            const current = view.state.doc.nodeAt(pos)
            const next = current?.attrs.textboxes as TextboxDisplay[] | undefined
            if (!current || !next) return
            view.dispatch(
              selectBoxAt(
                view.state.tr.setNodeAttribute(
                  pos,
                  'textboxes',
                  next.map((b, i) => (i === index ? { ...b, ...patch } : b)),
                ),
                pos,
                index,
              ),
            )
          }
          const cleanup = () => {
            rotator.style.transform = transform
            guide?.remove()
            cancelActive = null
          }
          cancelActive = trackMouseGesture(window, { move: onMove, commit: onUp, cancel: cleanup })
          return true
        },
      },
    },
  })
}

function dragDrawingGroup(
  view: EditorView,
  event: MouseEvent,
  wrapper: HTMLElement,
  pos: number,
  boxes: readonly TextboxDisplay[],
  elements: readonly HTMLElement[],
  index: number,
  source?: FloatingObjectDragDocument,
): (() => void) | null {
  const inGroup = (box: TextboxDisplay) =>
    box.drawingSource?.group && box.drawingSource.drawingIndex === index
  const first = boxes.findIndex(inGroup)
  const group = boxes[first]?.drawingSource?.group
  if (!group) return null
  const rects = elements.filter((_, i) => inGroup(boxes[i])).map((el) => el.getBoundingClientRect())
  if (!rects.length) return null
  const left = Math.min(...rects.map((r) => r.left))
  const right = Math.max(...rects.map((r) => r.right))
  const top = Math.min(...rects.map((r) => r.top))
  const bottom = Math.max(...rects.map((r) => r.bottom))
  const zoom = displayedCanvasScale(wrapper.closest<HTMLElement>('.doc-zoom'))
  const paper = source?.paperAt?.(top)
  const { scroller, scrollOffset } = captureDragScroll(wrapper)
  const guide = createDragGuide(
    wrapper.ownerDocument,
    'outline',
    left,
    top,
    right - left,
    bottom - top,
  )
  const x = event.clientX
  const y = event.clientY
  event.preventDefault()
  event.stopPropagation()
  view.dispatch(selectBoxAt(view.state.tr, pos, first))
  view.focus()
  const localDoc = view.state.doc
  const sourceDoc = source?.readState().doc
  const position = source ? source.toSource(pos) : pos
  if (position === undefined) return null

  const moves = drawingGroupTranslations(localDoc.nodeAt(pos)!.attrs)
  const previous = moves[index] ?? { dxEmu: 0, dyEmu: 0 }
  const followsText = group.inline || group.bandTopPx !== undefined
  // Keep the outline on its source paper. An in-flow band may not start
  // above its anchor paragraph, where preceding text cannot flow around it.
  const minX = paper ? Math.min(0, paper.left - left) : -Infinity
  const maxX = paper ? Math.max(0, paper.right - right) : Infinity
  const minY = Math.max(
    followsText ? (-(previous.dyEmu + group.originYEmu) * zoom) / DRAWING_EMU_PER_PX : -Infinity,
    paper ? Math.min(0, (followsText ? paper.bodyTop : paper.paperTop) - top) : -Infinity,
  )
  const maxY = paper
    ? Math.max(0, (followsText ? paper.bodyBottom : paper.paperBottom) - bottom)
    : Infinity
  let pointer = event
  let changed = false
  const targetAt = (e: MouseEvent) => {
    const scroll = scrollOffset()
    return {
      scroll,
      dx: Math.min(maxX, Math.max(minX, e.clientX - x + scroll.x)),
      dy: Math.min(maxY, Math.max(minY, e.clientY - y + scroll.y)),
    }
  }
  const paint = () => {
    const { dx, dy, scroll } = targetAt(pointer)
    if (!changed && Math.hypot(dx, dy) / zoom < 3) return
    changed = true
    guide.show(dx - scroll.x, dy - scroll.y)
  }
  const remove = () => {
    scroller?.removeEventListener('scroll', paint)
    guide.remove()
  }
  scroller?.addEventListener('scroll', paint, { passive: true })
  return trackMouseGesture(view.dom.ownerDocument.defaultView!, {
    move(e) {
      pointer = e
      paint()
    },
    cancel: remove,
    commit(e) {
      if (
        !changed ||
        view.isDestroyed ||
        !view.editable ||
        !view.dom.contains(wrapper) ||
        !view.state.doc.eq(localDoc)
      )
        return remove()
      const state = source?.readState() ?? view.state
      if (source && state.doc !== sourceDoc) return remove()
      const target = state.doc.nodeAt(position)
      if (!target?.eq(localDoc.nodeAt(pos)!)) return remove()
      const { dx, dy } = targetAt(e)
      const dxEmu = previous.dxEmu + Math.round((dx / zoom) * DRAWING_EMU_PER_PX)
      const dyEmu = previous.dyEmu + Math.round((dy / zoom) * DRAWING_EMU_PER_PX)
      if (dxEmu === previous.dxEmu && dyEmu === previous.dyEmu) return remove()
      const next = { ...moves }
      if (dxEmu || dyEmu) next[index] = { dxEmu, dyEmu }
      else delete next[index]
      const tr = selectBoxAt(
        state.tr.setNodeAttribute(
          position,
          DRAWING_GROUP_TRANSLATIONS,
          Object.keys(next).length ? next : null,
        ),
        position,
        first,
      ).setMeta(COMMIT_GEOMETRY, true)
      scroller?.removeEventListener('scroll', paint)
      if (source) {
        pointer = e
        paint()
        source.dispatch(tr.setMeta(HOLD_GEOMETRY_PAINT, { release: remove }))
        if (source.readState().doc !== state.doc) return
      } else view.dispatch(tr)
      remove()
    },
  })
}
