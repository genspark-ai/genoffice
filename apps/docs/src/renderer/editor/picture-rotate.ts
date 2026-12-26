/**
 * The round grip above a selected picture: dragging it turns the picture about its centre, as the
 * one of a shape does. It lies over the page rather than in it, so one grip serves a picture in a
 * line of text, among it, in a header and in a text box, and stays in reach at a page's top edge.
 */
import { closeHistory } from '@tiptap/pm/history'
import { NodeSelection, Plugin } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { splitTransform } from './image-rotation'
import { pageZoom } from './object-align'
import { selectedObjectUnits } from './object-multi-select'
import { selectedPicture } from './picture-keys'
import { PICTURE_PANE_FOCUSED } from './picture-pane-focus'
import { trackPointerDrag } from './pointer-drag'

/** from the picture's edge to the middle of the grip */
const REACH = 22
const RADIUS = 6
const SNAP_DEG = 15

/** the angle under the pointer while a picture is being turned, for the fields that show it */
let turning: number | null = null
const watchers = new Set<() => void>()
export const pictureTurning = (): number | null => turning
export function watchPictureTurning(changed: () => void): () => void {
  watchers.add(changed)
  return () => watchers.delete(changed)
}
function setTurning(deg: number | null): void {
  turning = deg
  document.body.classList.toggle('docs-pic-turning', deg !== null)
  for (const changed of watchers) changed()
}

interface Turnable {
  pos: number
  /** the element that carries the turn */
  el: HTMLElement
  attr: 'rotDeg' | 'imageRotDeg'
  deg: number
}

function turnable(view: EditorView): Turnable | null {
  const picked = view.editable ? selectedPicture(view.state) : null
  if (!picked || document.body.classList.contains('docs-crop-active')) return null
  const { pos, node } = picked
  // a line drawn as a picture, and one drawn from several of a group, have no turn of their own
  if (node.attrs.rule || node.attrs.layers || selectedObjectUnits(view.state).length > 1)
    return null
  const dom = view.nodeDOM(pos)
  if (!(dom instanceof HTMLElement)) return null
  const el = dom.matches('img')
    ? dom
    : (dom.querySelector<HTMLElement>('.doc-img-crop') ?? dom.querySelector('img'))
  if (!el) return null
  const attr = node.type.name === 'docInlineImage' ? 'rotDeg' : 'imageRotDeg'
  return { pos, el, attr, deg: Number(node.attrs[attr]) || 0 }
}

/**
 * Where the grip's middle goes, client px: outside the edge that is the picture's top, turned with
 * it. Where that is out of view, inside the edge; on a picture too low for that, past the bottom.
 */
function gripAt(picture: Turnable, deg: number, port: DOMRect | null) {
  const box = picture.el.getBoundingClientRect()
  if (!(box.width > 0) || !(box.height > 0)) return null
  const half = (picture.el.offsetHeight * pageZoom()) / 2
  const rad = (deg * Math.PI) / 180
  const at = (reach: number) => ({
    x: box.left + box.width / 2 + Math.sin(rad) * reach,
    y: box.top + box.height / 2 - Math.cos(rad) * reach,
  })
  const seen = ({ x, y }: { x: number; y: number }) =>
    !port ||
    (x - RADIUS >= port.left &&
      x + RADIUS <= port.right &&
      y - RADIUS >= port.top &&
      y + RADIUS <= port.bottom)
  const places = [
    at(half + REACH),
    ...(half > 1.5 * REACH ? [at(half - REACH)] : [at(-half - REACH)]),
  ]
  return places.find(seen) ?? null
}

const portOf = (view: EditorView): DOMRect | null =>
  view.dom.closest('.editor-scroll')?.getBoundingClientRect() ?? null

/** the part of the window the grip of the selected picture takes; null without one */
export function rotateGripBox(view: EditorView) {
  const picture = turnable(view)
  const at = picture && gripAt(picture, picture.deg, portOf(view))
  if (!at) return null
  const { x, y } = at
  return { left: x - RADIUS, top: y - RADIUS, right: x + RADIUS, bottom: y + RADIUS }
}

export function pictureRotatePlugin(): Plugin {
  return new Plugin({
    view(view) {
      let grip: HTMLElement | null = null
      let raf = 0
      let settle = 0
      const gripEl = (): HTMLElement => {
        if (grip) return grip
        grip = document.createElement('div')
        grip.className = 'doc-pic-rotate-handle'
        grip.addEventListener('mousedown', onDown)
        document.body.append(grip)
        return grip
      }
      const show = (picture: Turnable | null, deg: number) => {
        const at = picture && gripAt(picture, deg, turning === null ? portOf(view) : null)
        if (!at) {
          if (grip) grip.hidden = true
          return
        }
        const el = gripEl()
        el.hidden = false
        el.style.left = `${at.x}px`
        el.style.top = `${at.y}px`
      }
      const place = () => {
        raf = 0
        if (turning !== null) return
        const working = view.hasFocus() || view.dom.classList.contains(PICTURE_PANE_FOCUSED)
        const picture = working ? turnable(view) : null
        show(picture, picture?.deg ?? 0)
      }
      const schedule = () => {
        if (!raf) raf = requestAnimationFrame(place)
      }
      function onDown(event: MouseEvent) {
        const picture = event.button === 0 ? turnable(view) : null
        if (!picture) return
        // keeps the focus, and so the selection, in the editor
        event.preventDefault()
        event.stopPropagation()
        const { pos, el, attr, deg: from } = picture
        const box = el.getBoundingClientRect()
        const angle = (e: MouseEvent) =>
          (Math.atan2(
            e.clientY - (box.top + box.height / 2),
            e.clientX - (box.left + box.width / 2),
          ) *
            180) /
          Math.PI
        const start = angle(event)
        const turned = (e: MouseEvent): number => {
          const raw = from + angle(e) - start
          const deg = e.shiftKey ? Math.round(raw / SNAP_DEG) * SNAP_DEG : Math.round(raw)
          return ((deg % 360) + 360) % 360
        }
        const base = el.style.transform
        const { translate, rest } = splitTransform(base)
        let moved = false
        const end = () => {
          el.style.transform = base
          setTurning(null)
          schedule()
        }
        trackPointerDrag({
          move: (e) => {
            if (!moved && Math.hypot(e.clientX - event.clientX, e.clientY - event.clientY) < 2)
              return
            moved = true
            const deg = turned(e)
            setTurning(deg)
            el.style.transform = `${translate} rotate(${deg - from}deg) ${rest}`.trim()
            show(picture, deg)
          },
          drop: (e) => {
            end()
            const deg = turned(e)
            const node = view.state.doc.nodeAt(pos)
            if (!moved || deg === from || !node || !(attr in node.attrs)) return
            const tr = closeHistory(view.state.tr).setNodeMarkup(pos, undefined, {
              ...node.attrs,
              // no turn is no attribute, so the file keeps a plain picture
              [attr]: deg || null,
            })
            view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
          },
          cancel: end,
        })
      }
      window.addEventListener('scroll', schedule, true)
      window.addEventListener('resize', schedule)
      const cropping = new MutationObserver(schedule)
      cropping.observe(document.body, { attributeFilter: ['class'] })
      view.dom.addEventListener('focus', schedule)
      view.dom.addEventListener('blur', schedule)
      return {
        update: () => {
          schedule()
          // the pages are laid out again after the edit that moved the picture
          window.clearTimeout(settle)
          settle = window.setTimeout(schedule, 150)
        },
        destroy: () => {
          cancelAnimationFrame(raf)
          window.clearTimeout(settle)
          window.removeEventListener('scroll', schedule, true)
          window.removeEventListener('resize', schedule)
          cropping.disconnect()
          view.dom.removeEventListener('focus', schedule)
          view.dom.removeEventListener('blur', schedule)
          grip?.remove()
        },
      }
    },
  })
}
