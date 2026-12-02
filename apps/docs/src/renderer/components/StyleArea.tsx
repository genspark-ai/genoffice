import { useEffect, useRef, type MouseEvent as ReactMouseEvent } from 'react'
import type { Editor } from '@tiptap/core'
import { useI18n } from '../i18n/locale'
import { setStyleAreaTwips, STYLE_AREA_MAX_TWIPS } from '../style-area'
import { paragraphStyleLabel, type StyleMap } from '../style-gallery'

const TWIPS_PER_PX = 15
/** dragged narrower than this the area closes, as Word's does at the window edge */
const CLOSE_BELOW_PX = 12
const TABLE_PARTS = new Set(['docTable', 'docTableRow', 'docTableCell', 'docTableHeader'])
/** cells side by side share a line: the first paragraph on it is the one named */
const SAME_LINE_PX = 6

/** the width a drag of the boundary by `dx` px leaves, in px; 0 closes the area */
export function draggedStyleAreaPx(startPx: number, dx: number): number {
  const px = Math.min(STYLE_AREA_MAX_TWIPS / TWIPS_PER_PX, startPx + dx)
  return px < CLOSE_BELOW_PX ? 0 : Math.round(px)
}

/**
 * The style area of Draft and Outline views: a column left of the text that
 * names the style of each paragraph on its first line. Window chrome only:
 * it is drawn outside the page and no print or export path sees it.
 */
export function StyleArea({
  editor,
  widthPx,
  styles,
}: {
  editor: Editor
  widthPx: number
  styles: StyleMap | undefined
}) {
  const { t } = useI18n()
  const layerRef = useRef<HTMLDivElement>(null)
  const labelRef = useRef((styleId: string | null): string => styleId ?? '')
  labelRef.current = (styleId) => paragraphStyleLabel(styleId, styles, t)

  useEffect(() => {
    const layer = layerRef.current
    const pane = layer?.closest<HTMLElement>('.editor-scroll')
    if (!layer || !pane) return
    const band = layer.firstElementChild as HTMLElement
    let frame = 0
    const sync = () => {
      frame = 0
      if (editor.isDestroyed) return
      const { view } = editor
      const layerTop = layer.getBoundingClientRect().top
      band.style.top = `${pane.getBoundingClientRect().top - pane.scrollTop - layerTop}px`
      band.style.height = `${pane.scrollHeight}px`
      let used = 1
      let lowest = -Infinity
      view.state.doc.descendants((node, offset) => {
        if (!node.isTextblock) return TABLE_PARTS.has(node.type.name)
        const el = view.nodeDOM(offset)
        // Outline view hides body text: a hidden paragraph has no row
        if (!(el instanceof HTMLElement) || el.offsetParent === null) return false
        const top = el.getBoundingClientRect().top
        if (top < lowest + SAME_LINE_PX) return false
        lowest = top
        let row = layer.children[used] as HTMLElement | undefined
        if (!row) {
          row = document.createElement('div')
          row.className = 'style-area-name'
          layer.appendChild(row)
        }
        const name = labelRef.current(node.attrs.styleId as string | null)
        if (row.textContent !== name) row.textContent = name
        row.style.top = `${(top - layerTop).toFixed(1)}px`
        used++
        return false
      })
      while (layer.children.length > used) layer.lastElementChild?.remove()
    }
    const ask = () => {
      if (!frame) frame = requestAnimationFrame(sync)
    }
    ask()
    editor.on('transaction', ask)
    const resized = new ResizeObserver(ask)
    resized.observe(editor.view.dom)
    return () => {
      cancelAnimationFrame(frame)
      editor.off('transaction', ask)
      resized.disconnect()
    }
  }, [editor, widthPx, styles])

  const startDrag = (event: ReactMouseEvent) => {
    const pane = layerRef.current?.closest<HTMLElement>('.editor-scroll')
    if (event.button !== 0 || !pane) return
    event.preventDefault()
    const startX = event.clientX
    const widthAt = (e: MouseEvent) => draggedStyleAreaPx(widthPx, e.clientX - startX)
    const onMove = (e: MouseEvent) => pane.style.setProperty('--style-area-w', `${widthAt(e)}px`)
    const onUp = (e: MouseEvent) => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
      // put back what React wrote, for the drag that ends where it began
      pane.style.setProperty('--style-area-w', `${widthPx}px`)
      setStyleAreaTwips(widthAt(e) * TWIPS_PER_PX)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
  }

  return (
    <div className="style-area" ref={layerRef} aria-hidden="true">
      <div className="style-area-band">
        <div className="style-area-grip" onMouseDown={startDrag} />
      </div>
    </div>
  )
}
