type GuideKind = 'column' | 'row' | 'outline'

/** Viewport-only feedback. The guide is outside the editor and owns no model or
 * pagination state. All dimensions passed here are client pixels. */
export function createDragGuide(
  document: Document,
  kind: GuideKind,
  left: number,
  top: number,
  width: number,
  height: number,
) {
  const guide = document.createElement('div')
  guide.className = 'doc-drag-guide'
  guide.dataset.kind = kind
  guide.setAttribute('aria-hidden', 'true')
  const baseWidth = Math.max(1, width)
  const baseHeight = Math.max(1, height)
  guide.style.width = `${baseWidth}px`
  guide.style.height = `${baseHeight}px`
  guide.style.transformOrigin = 'top left'

  return {
    show(dx = 0, dy = 0, nextWidth = width, nextHeight = height) {
      guide.style.transform = `translate3d(${left + dx}px, ${top + dy}px, 0) scale(${nextWidth / baseWidth}, ${nextHeight / baseHeight})`
      if (!guide.isConnected) document.body.append(guide)
    },
    remove() {
      guide.remove()
    },
  }
}
