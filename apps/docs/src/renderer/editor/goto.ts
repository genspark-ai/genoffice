/**
 * Word's Edit ▸ Go To: resolve a target (page, section, line, bookmark, comment,
 * note, table, heading) to a document position. Document-structure targets are
 * read from the ProseMirror doc; page / section / line targets need the last
 * pagination pass (`PageLayout`), which App feeds through a ref.
 */
import type { Node as PmNode } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'
import { BlockIndex } from '../pagination-index'
import { sliceStartsVisiblePage } from '../pagination-slices'
import type { FlowCarry, PageCut } from '../pagination-cuts'
import type {
  BlockBox,
  PageSlice,
  RowSplitPatch,
  SectionGeom,
  SectionHfHeights,
} from '../pagination-types'

export type GoToTarget =
  | 'page'
  | 'section'
  | 'line'
  | 'bookmark'
  | 'comment'
  | 'footnote'
  | 'endnote'
  | 'table'
  | 'heading'

export const GOTO_TARGETS: readonly GoToTarget[] = [
  'page',
  'section',
  'line',
  'bookmark',
  'comment',
  'footnote',
  'endnote',
  'table',
  'heading',
]

export interface GoToItem {
  pos: number
  label: string
}

export interface PageLayout {
  /** Physical page leads published by the pass that measured this model revision. */
  pageStarts?: { document: PmNode; positions: Array<number | null> }
  blocks: BlockBox[]
  slices: PageSlice[]
  sections: Array<{ firstBlockIndex: number }>
  /** the pass's PageCut list (one per slice), geometry and row splits: what the preview sheets print */
  cuts: PageCut[]
  geoms: SectionGeom[]
  hfHeights: SectionHfHeights[]
  rowSplits: RowSplitPatch[]
  /** float-carry spacers of split floating tables (flow displacement, flowOffsetAt) */
  carries: FlowCarry[]
}

/** structural targets in document order (bookmarks carry their name as label) */
export function listGoToItems(doc: PmNode, target: GoToTarget): GoToItem[] {
  const items: GoToItem[] = []
  const seenComments = new Set<string>()
  doc.descendants((node, pos) => {
    switch (target) {
      case 'heading':
        if (node.type.name === 'docHeading')
          items.push({ pos, label: node.textContent.slice(0, 60) })
        return true
      case 'table':
        if (node.type.name === 'docTable') {
          items.push({ pos, label: node.textContent.slice(0, 60) })
          return false
        }
        return true
      case 'footnote':
      case 'endnote':
        if (node.type.name === 'docNoteRef' && node.attrs.kind === target)
          items.push({ pos, label: String(node.attrs.num ?? '') })
        return true
      case 'bookmark': {
        const names = node.attrs?.bookmarks as string[] | null | undefined
        if (Array.isArray(names)) for (const name of names) items.push({ pos, label: name })
        return true
      }
      case 'comment': {
        if (!node.isText) return true
        for (const mark of node.marks) {
          if (mark.type.name !== 'comment') continue
          for (const id of String(mark.attrs.ids ?? '').split(' ')) {
            if (!id || seenComments.has(id)) continue
            seenComments.add(id)
            items.push({ pos, label: node.text?.slice(0, 60) ?? '' })
          }
        }
        return true
      }
      default:
        return false
    }
  })
  return items
}

/** first block of each visible page (parity blanks share a start and draw nothing) */
export function visiblePageStartBlocks(layout: PageLayout): number[] {
  const { blocks, slices } = layout
  if (blocks.length === 0) return []
  const index = new BlockIndex(blocks)
  const starts = [0]
  for (let i = 1; i < slices.length; i++) {
    const s = slices[i]
    const prev = slices[i - 1]
    const visible = s.start !== prev.start || prev.end === prev.start
    if (!visible) continue
    const b = index.firstAtTop(s.start)
    if (b >= 0 && b !== starts[starts.length - 1]) starts.push(b)
  }
  return starts
}

const blockPos = (view: EditorView, block: BlockBox | undefined): number | null => {
  if (!block?.el || !view.dom.contains(block.el)) return null
  try {
    return view.posAtDOM(block.el, 0)
  } catch {
    return null
  }
}

/** Find the source block containing `pos` in this revision, or -1. */
export function blockIndexAtPos(view: EditorView, layout: PageLayout, pos: number): number {
  if (layout.pageStarts && layout.pageStarts.document === view.state.doc) {
    for (let i = layout.blocks.length - 1; i >= 0; i--) {
      const block = layout.blocks[i]
      if (block.el) break
      if (block.sourcePos !== undefined && block.sourcePos <= pos) return i
    }
  }
  let node: Node | null
  try {
    node = view.domAtPos(pos).node
  } catch {
    return -1
  }
  return layout.blocks.findIndex((b) => b.el && b.el.contains(node))
}

/** 1-based visible page of a block */
export function pageOfBlock(layout: PageLayout, blockIndex: number): number {
  const starts = visiblePageStartBlocks(layout)
  let page = 1
  for (let i = 1; i < starts.length; i++) if (starts[i] <= blockIndex) page = i + 1
  return page
}

export function pagePositions(view: EditorView, layout: PageLayout): Array<number | null> {
  if (layout.pageStarts?.document === view.state.doc) return layout.pageStarts.positions
  return visiblePageStartBlocks(layout).map((i) => blockPos(view, layout.blocks[i]))
}

export function physicalPagePositions(
  slices: readonly PageSlice[],
  positionsByCut: ReadonlyMap<number, number>,
): Array<number | null> {
  const positions: Array<number | null> = []
  slices.forEach((slice, i) => {
    if (!sliceStartsVisiblePage(slice, slices[i - 1])) return
    const start = i === 0 ? 0 : positionsByCut.get(i)
    positions.push(slice.end === slice.start ? null : (start ?? null))
  })
  return positions
}

export function sectionPositions(view: EditorView, layout: PageLayout): Array<number | null> {
  return layout.sections.map((s, index) => {
    if (layout.pageStarts?.document === view.state.doc) {
      const retained = layout.blocks.find((b) => b.section === index && b.sourcePos !== undefined)
      if (retained) return retained.sourcePos!
    }
    const block =
      layout.blocks.find((b) => b.docxIndex === s.firstBlockIndex) ??
      layout.blocks[Math.min(s.firstBlockIndex, layout.blocks.length - 1)]
    return blockPos(view, block)
  })
}

/** Number of navigable lines in each block. Virtual spill blocks have no source caret. */
export function lineCounts(layout: PageLayout): number[] {
  return layout.blocks.map((b) => {
    if (b.el) return Math.max(1, b.lineBoxes?.length ?? 1)
    return b.sourcePos === undefined ? 0 : 1 + (b.paragraphLines?.continuationOffsets?.length ?? 0)
  })
}

/** index of the line box containing a vertical offset inside the block (clamped) */
export function lineAtOffset(
  lineBoxes: Array<{ offsetInBlock: number; height: number }> | undefined,
  offsetInBlock: number,
): number {
  if (!lineBoxes || lineBoxes.length === 0) return 0
  let idx = 0
  for (let i = 0; i < lineBoxes.length; i++) {
    if (offsetInBlock >= lineBoxes[i].offsetInBlock) idx = i
  }
  return idx
}

function mountedLineBlock(
  view: EditorView,
  layout: PageLayout,
  block: BlockBox,
): HTMLElement | null {
  if (block.el) return block.el
  if (
    !block.lineBoxes ||
    block.sourcePos === undefined ||
    layout.pageStarts?.document !== view.state.doc
  )
    return null
  const el = view.nodeDOM(block.sourcePos)
  return el instanceof HTMLElement ? el : null
}

/** 0-based document line under the caret: lines of the blocks before it plus its line within the block */
export function lineIndexAtPos(view: EditorView, layout: PageLayout, pos: number): number {
  const bi = blockIndexAtPos(view, layout, pos)
  if (bi < 0) return 0
  const counts = lineCounts(layout)
  const before = counts.slice(0, bi).reduce((a, b) => a + b, 0)
  const block = layout.blocks[bi]
  const el = mountedLineBlock(view, layout, block)
  if (!el && block.sourcePos !== undefined) {
    const offset = pos - block.sourcePos
    return (
      before + (block.paragraphLines?.continuationOffsets?.filter((p) => p <= offset).length ?? 0)
    )
  }
  if (!el || block.height <= 0) return before
  let caretTop: number
  try {
    const c = view.coordsAtPos(pos)
    caretTop = (c.top + c.bottom) / 2
  } catch {
    return before
  }
  const rect = el.getBoundingClientRect()
  const zoom = rect.height / block.height
  return before + lineAtOffset(block.lineBoxes, (caretTop - rect.top) / zoom)
}

/** Document position of the 1-based line in the measured layout. */
export function linePosition(view: EditorView, layout: PageLayout, line: number): number | null {
  const counts = lineCounts(layout)
  let acc = 0
  for (let i = 0; i < counts.length; i++) {
    if (line <= acc + counts[i]) {
      const block = layout.blocks[i]
      const index = line - acc - 1
      const el = mountedLineBlock(view, layout, block)
      const box = block.lineBoxes?.[index]
      if (el && box && block.height > 0 && view.dom.contains(el)) {
        const rect = el.getBoundingClientRect()
        const point = {
          left: rect.left + 2,
          top: rect.top + (box.offsetInBlock + box.height / 2) * (rect.height / block.height),
        }
        // A mounted page may clip part of a paragraph or sit outside the viewport.
        // Only the visible fragment can resolve its native caret, including on an empty line.
        if (block.el || el.contains(view.root.elementFromPoint(point.left, point.top))) {
          const hit = view.posAtCoords(point)
          if (hit) return hit.pos
        }
      }
      if (!block.el && block.sourcePos !== undefined) {
        if (layout.pageStarts?.document !== view.state.doc) return null
        if (index === 0) return block.sourcePos
        const offset = block.paragraphLines?.continuationOffsets?.[index - 1]
        return offset === undefined ? null : block.sourcePos + offset
      }
      return blockPos(view, block)
    }
    acc += counts[i]
  }
  return null
}

/**
 * Word's Go To input: a plain number is absolute (1-based), `+N` / `-N` move
 * from `current`; empty means "next". Returns the 0-based index into `count`
 * items, clamped, or null when nothing parses.
 */
export function resolveGoToIndex(
  input: string,
  current: number,
  count: number,
  dir: 1 | -1 = 1,
): number | null {
  if (count <= 0) return null
  const s = input.trim()
  const clamp = (i: number) => Math.max(0, Math.min(count - 1, i))
  if (!s) return clamp(current + dir)
  const rel = /^([+-])(\d+)$/.exec(s)
  if (rel) return clamp(current + (rel[1] === '+' ? 1 : -1) * Number(rel[2]))
  if (/^\d+$/.test(s)) return clamp(Number(s) - 1)
  return null
}
