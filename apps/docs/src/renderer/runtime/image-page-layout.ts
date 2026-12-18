import type { Editor } from '@tiptap/core'
import type { Node } from '@tiptap/pm/model'
import type { DocsImagePageRect } from '../../shared/document-query'
import { pageFramesFromGaps, type PageFrame } from '../editor/pagination-gaps'
import type { PageCut } from '../pagination-cuts'

interface ImagePageLayout {
  doc: Node
  wrap: HTMLElement
  zoom: number
  firstPage: { left: number; width: number } | undefined
  cuts: readonly PageCut[]
  frames?: PageFrame[]
}

const imagePageLayouts = new WeakMap<Editor, ImagePageLayout>()
const modelImageReaders = new WeakMap<Editor, (pos: number) => DocsImagePageRect | null>()

/** Bounded pages have their own DOM and page origins. Keep the reader separate
 * from native invalidation so handoff cannot retain obsolete geometry. */
export function registerModelImageReader(
  editor: Editor,
  read: (pos: number) => DocsImagePageRect | null,
) {
  modelImageReaders.set(editor, read)
  return () => {
    if (modelImageReaders.get(editor) === read) modelImageReaders.delete(editor)
  }
}

export function invalidateImagePageLayout(editor: Editor): void {
  imagePageLayouts.delete(editor)
}

/** Publish the inputs to the settled print layout for image queries. */
export function publishImagePageLayout(
  editor: Editor,
  wrap: HTMLElement,
  zoom: number,
  firstPage: { left: number; width: number } | undefined,
  cuts: readonly PageCut[],
): void {
  imagePageLayouts.set(editor, {
    doc: editor.state.doc,
    wrap,
    zoom,
    firstPage,
    cuts,
  })
}

export function renderedImageBounds(dom: globalThis.Node | null | undefined): DOMRect | null {
  if (!(dom instanceof HTMLElement)) return null
  const image =
    dom instanceof HTMLImageElement
      ? dom
      : dom.querySelector<HTMLImageElement>('img.doc-protected-img, img.doc-inline-img')
  if (!image || image.checkVisibility?.({ visibilityProperty: true }) === false) return null

  const displayedImage = image.closest('.doc-img-crop') ?? image
  const bounds = displayedImage.getBoundingClientRect()
  return bounds.width > 0 && bounds.height > 0 ? bounds : null
}

export function measureImagePageRect(editor: Editor, pos: number): DocsImagePageRect | null {
  const readModelImage = modelImageReaders.get(editor)
  if (readModelImage) return readModelImage(pos)
  const layout = imagePageLayouts.get(editor)
  if (!layout || layout.doc !== editor.state.doc || !layout.wrap.contains(editor.view.dom))
    return null
  const bounds = renderedImageBounds(editor.view.nodeDOM(pos))
  if (!bounds) return null
  const origin = layout.wrap.getBoundingClientRect()
  const left = (bounds.left - origin.left) / layout.zoom
  const top = (bounds.top - origin.top) / layout.zoom
  const width = bounds.width / layout.zoom
  const height = bounds.height / layout.zoom

  // A floating picture can cross a page edge. Choose the page that contains
  // most of the visible bounding box, or report unavailable if ambiguous.
  let overlap = 0
  let box: DocsImagePageRect | null = null
  const frames = (layout.frames ??= pageFramesFromGaps(
    layout.wrap,
    layout.zoom,
    layout.firstPage,
    layout.cuts,
  ))
  frames.forEach((frame, index) => {
    const x = Math.min(left + width, frame.left + frame.width) - Math.max(left, frame.left)
    const y = Math.min(top + height, frame.bottom) - Math.max(top, frame.top)
    if (x <= 0 || y <= 0) return
    const area = x * y
    if (area === overlap) box = null
    if (area > overlap) {
      overlap = area
      box = {
        pageNumber: index + 1,
        leftPx: left - frame.left,
        topPx: top - frame.top,
        widthPx: width,
        heightPx: height,
      }
    }
  })
  return box
}
