import { useRef, useState, type CSSProperties, type ReactNode } from 'react'
import type { Editor } from '@tiptap/core'
import { RULER_BAR_UNIT } from '@genoffice/ui/ribbon-metrics'
import { useRulerFollow } from './ruler-follow'

// Word for Mac's ruler bar height at every zoom (15px band + 1px rule + 6px strip)
export { RULER_BAR_UNIT }

/**
 * Word's horizontal ruler bar: fixed above the document view, outside the
 * scrolling pages. The scale inside is spread by the document zoom and lined up
 * with the page (centered over the page column, following horizontal scroll).
 */
export function RulerBar({
  editor,
  zoom,
  pageWidthPx,
  children,
}: {
  editor: Editor | null
  /** document zoom factor (1 = 100%) */
  zoom: number
  /** the ruler's unzoomed width: the page width */
  pageWidthPx: number
  children: ReactNode
}) {
  const barRef = useRef<HTMLDivElement>(null)
  const [left, setLeft] = useState<number | null>(null)
  useRulerFollow(editor, () => {
    const bar = barRef.current
    if (!bar || !editor || editor.isDestroyed) return
    const live = (editor.view.dom as HTMLElement).closest('.doc-live')
    if (!live) return
    const lr = live.getBoundingClientRect()
    const br = bar.getBoundingClientRect()
    const next = lr.left + (lr.width - pageWidthPx * zoom) / 2 - br.left
    setLeft((prev) => (prev !== null && Math.abs(prev - next) < 0.25 ? prev : next))
  })
  return (
    <div className="ruler-bar" ref={barRef} style={{ height: RULER_BAR_UNIT }}>
      {left !== null && (
        <div
          className="ruler-bar-host"
          style={{ left, '--ruler-left': `${left}px` } as CSSProperties}
        >
          {children}
        </div>
      )}
    </div>
  )
}
