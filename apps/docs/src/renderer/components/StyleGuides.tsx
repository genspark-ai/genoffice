import { useEffect, useRef } from 'react'
import { createPortal } from 'react-dom'
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { allStyleEntries, blockStyleId, type StyleMap } from '../style-gallery'

const COLOURS = 8
/** a guide stands this far left of the text; one beside another steps out by LANE_PX */
const BAR_GAP_PX = 9
const LANE_PX = 24
const TAG_PX = 15
/** what is left of a paragraph between two page breaks, when it is less than a line */
const SLIVER_PX = 3

/** the number each paragraph style in use goes by, counted down the pane's list */
export function styleGuideNumbers(doc: PmNode | null, styles: StyleMap): Map<string, number> {
  const used = new Set<string>()
  doc?.descendants((node) => {
    if (!node.isTextblock) return true
    const id = blockStyleId(node, styles)
    if (id) used.add(id)
    return false
  })
  const listed = allStyleEntries(styles).map((info) => info.styleId)
  const inOrder = [...listed.filter((id) => used.has(id)), ...used]
  return new Map([...new Set(inOrder)].map((id, i) => [id, i + 1]))
}

export const guideColour = (n: number): string => `var(--docs-guide-${((n - 1) % COLOURS) + 1})`

export interface GuideSpan {
  n: number
  /** left edge of the text column the guide stands beside */
  x: number
  top: number
  bottom: number
  /** where the paragraph begins, not where it goes on after a page break */
  first: boolean
}

/**
 * Paragraphs side by side (table cells) stand at the same height: those of one
 * style share a guide, those of another get their own further out.
 */
export function layGuides(spans: readonly GuideSpan[]): (GuideSpan & { lane: number })[] {
  const out: (GuideSpan & { lane: number })[] = []
  for (const span of spans) {
    let lane = 0
    // only the last few can still reach this far down
    const beside = out
      .slice(-40)
      .filter(
        (o) => Math.abs(o.x - span.x) < 1 && o.bottom > span.top + 1 && o.top < span.bottom - 1,
      )
    const same = beside.find((o) => o.n === span.n)
    if (same) {
      same.top = Math.min(same.top, span.top)
      same.bottom = Math.max(same.bottom, span.bottom)
      continue
    }
    while (beside.some((o) => o.lane === lane)) lane++
    out.push({ ...span, lane })
  }
  return out
}

/** the parts of [top, bottom] the page breaks inside a paragraph leave */
export function cutByGaps(
  top: number,
  bottom: number,
  gaps: readonly { top: number; bottom: number }[],
): { top: number; bottom: number }[] {
  const out: { top: number; bottom: number }[] = []
  let at = top
  for (const gap of gaps) {
    if (gap.bottom <= at || gap.top >= bottom) continue
    if (gap.top - at > SLIVER_PX) out.push({ top: at, bottom: gap.top })
    at = Math.max(at, gap.bottom)
  }
  if (bottom - at > SLIVER_PX) out.push({ top: at, bottom })
  return out
}

/** every paragraph's guide, in window coordinates */
function measure(editor: Editor, styles: StyleMap, numbers: ReadonlyMap<string, number>) {
  const { view } = editor
  const spans: GuideSpan[] = []
  view.state.doc.forEach((block, blockPos) => {
    const blockEl = view.nodeDOM(blockPos)
    // cells and the like stand in from their block: its edge is the one they share
    const outer =
      !block.isTextblock && blockEl instanceof HTMLElement
        ? blockEl.getBoundingClientRect().left
        : null
    const add = (node: PmNode, pos: number) => {
      const n = numbers.get(blockStyleId(node, styles) ?? '')
      const el = view.nodeDOM(pos)
      // Outline view hides body text: a hidden paragraph has no guide
      if (!n || !(el instanceof HTMLElement) || el.offsetParent === null) return
      const box = el.getBoundingClientRect()
      const scale = el.offsetWidth > 0 ? box.width / el.offsetWidth : 1
      const indent = outer === null ? parseFloat(getComputedStyle(el).marginLeft) || 0 : 0
      const gaps = [...el.querySelectorAll('.page-gap')].map((g) => g.getBoundingClientRect())
      let first = true
      // one box per text column it runs through
      for (const rect of el.getClientRects()) {
        for (const part of cutByGaps(rect.top, rect.bottom, gaps)) {
          spans.push({ n, x: outer ?? rect.left - indent * scale, ...part, first })
          first = false
        }
      }
    }
    if (block.isTextblock) add(block, blockPos)
    else
      block.descendants((node, offset) => {
        if (!node.isTextblock) return true
        add(node, blockPos + 1 + offset)
        return false
      })
  })
  return layGuides(spans)
}

/**
 * Word's styles guides: beside each paragraph the number and colour its style
 * has in the Styles pane. Window chrome: drawn over the page from outside it,
 * so neither the file nor print or export knows of them.
 */
export function StyleGuides({
  editor,
  styles,
  numbers,
  zoom,
}: {
  editor: Editor
  styles: StyleMap
  numbers: ReadonlyMap<string, number>
  /** scales the page without a change of size an observer would see */
  zoom: number
}) {
  const layerRef = useRef<HTMLDivElement>(null)
  const pane = editor.view.dom.closest<HTMLElement>('.editor-scroll')

  useEffect(() => {
    const layer = layerRef.current
    if (!layer || !pane) return
    let frame = 0
    const sync = () => {
      frame = 0
      if (editor.isDestroyed) return
      const origin = layer.getBoundingClientRect()
      const guides = measure(editor, styles, numbers)
      guides.forEach((guide, i) => {
        let row = layer.children[i] as HTMLElement | undefined
        if (!row) {
          row = document.createElement('div')
          row.className = 'style-guide'
          row.appendChild(document.createElement('span'))
          layer.appendChild(row)
        }
        const height = guide.bottom - guide.top
        const tag = Math.min(TAG_PX, height)
        const css = [
          `left:${(guide.x - origin.left - BAR_GAP_PX - guide.lane * LANE_PX).toFixed(1)}px`,
          `top:${(guide.top - origin.top).toFixed(1)}px`,
          `height:${height.toFixed(1)}px`,
          `--guide:${guideColour(guide.n)}`,
          `--guide-tag:${tag.toFixed(1)}px`,
        ].join(';')
        if (row.dataset.css !== css) {
          row.style.cssText = css
          row.dataset.css = css
        }
        const text = guide.first ? String(guide.n) : ''
        if (row.firstChild!.textContent !== text) row.firstChild!.textContent = text
      })
      while (layer.children.length > guides.length) layer.lastElementChild?.remove()
    }
    const ask = () => {
      if (!frame) frame = requestAnimationFrame(sync)
    }
    ask()
    editor.on('transaction', ask)
    // the window's width and a picture that finished loading move the text
    const resized = new ResizeObserver(ask)
    for (const el of [pane, ...pane.children, editor.view.dom])
      if (el !== layer) resized.observe(el)
    return () => {
      cancelAnimationFrame(frame)
      editor.off('transaction', ask)
      resized.disconnect()
    }
  }, [editor, pane, styles, numbers, zoom])

  return (
    pane && createPortal(<div className="style-guides" ref={layerRef} aria-hidden="true" />, pane)
  )
}
