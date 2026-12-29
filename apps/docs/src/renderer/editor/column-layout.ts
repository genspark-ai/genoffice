import { charCellSpacingCss } from '../char-grid'
import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import { splitFloatStyle } from '../pagination-lines'
import type {
  ColumnCutShape,
  ColumnTableShape,
  ColumnSplitShape,
  ColumnTurnShape,
  VerticalBlockSpec,
} from '../pagination-types'
import { TopLevelPositions } from './top-level-pos'
import type { LayoutBatch, PageGapSpec } from './pagination-gaps'
import { columnDecoration, mapColumnDecorations } from './column-layout-recovery'
import { isPhasedContentPending } from '../phased-content'

const key = new PluginKey<DecorationSet>('columnLayout')

/**
 * Column canvas layout (every document with a multi-column section).
 *
 * The engine keeps its 1-D single-flow virtual coordinates; this extension only
 * *paints* the flow into columns: each block in a multi-column region gets its
 * section's column width plus a constant per-column translate, and blocks of
 * later regions on the same page translate up over the space the columns
 * vacated (the page gap below pulls the next page up by the same amount).
 * Decorations are visual-only; measurement runs in the `.measuring-columns`
 * state, whose CSS neutralizes the transforms (widths stay — the engine's line
 * boxes must reflect column wrapping).
 *
 * A block is placed into the column containing its top. A paragraph the
 * engine cut at the seams of the next equal-width columns of the same region
 * (ColumnCutShape) is painted as one CSS multicol box whose fragments are those
 * columns: a widget at each cut forces the column break and lifts the next
 * line onto its column's top, and the box keeps its measured height, so the
 * flow below does not move. It stays one ProseMirror node, edited, selected
 * and hit-tested natively in every fragment. A paragraph the engine cut at a
 * page turn, from the last column to the next page's first (ColumnTurnShape),
 * spans both columns' x range with a left float pushing the head lines over
 * and a right float keeping the tail lines in the first column; the page gap
 * inside it and its bottom margin absorb the head's lift. Its lines are real
 * line boxes of one node, so editing, selection and hit-testing stay native.
 * Columns of different widths take the same two shapes: the box is as wide as
 * the wider column and a float narrows the lines of the narrower one.
 * A table whose rows run on into further columns, on the same page or over
 * page turns, is painted as a multicol container too (table shape,
 * doc-col-table): its tracks are the columns it uses, with one row of tracks
 * per page, and a seam row before each part's first row breaks into the next
 * track. The rows stay one table.
 * Any other block the engine split across columns paints overflowing its
 * column bottom.
 */
export const ColumnLayoutExtension = Extension.create({
  name: 'columnLayout',

  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set, oldState) {
            const next = tr.getMeta(key) as DecorationSet | undefined
            if (next) return next
            return mapColumnDecorations(set, tr, oldState.doc)
          },
        },
        props: {
          decorations(state) {
            return key.getState(state)
          },
          handleKeyDown(view, event) {
            if (event.key !== 'ArrowUp' && event.key !== 'ArrowDown') return false
            if (event.ctrlKey || event.metaKey || event.altKey) return false
            return cutLineMove(view, event.key === 'ArrowUp' ? -1 : 1, event.shiftKey)
          },
        },
        view: () => ({ update: (view) => caretIntoTail(view) }),
      }),
    ]
  },
})

export interface ColumnBlockSpec {
  /** top-level block element (same anchoring as page gaps) */
  el: HTMLElement
  /** column width (px); absent for single-column regions (natural width) */
  widthPx?: number
  /** owning section's content width (--doc-content-w): tables resolve their spill/centering caps against it */
  contentWPx?: number
  /** owning section's side margins (--doc-margin-left/right overrides) */
  marginLeftPx?: number
  marginRightPx?: number
  /** owning section's top margin (--doc-margin-top override) in docs whose sections disagree on it */
  marginTopPx?: number
  /** owning section's typed docGrid pitch (pt) in mixed-grid docs; 0 = untyped
   *  section (opts out like snapToGrid=0 via doc-grid-nosnap) */
  gridPitchPt?: number
  /** owning section's character-grid letter-spacing delta (pt) in docs whose
   *  sections disagree on docGrid charSpace (doc-charspace-block) */
  charSpacePt?: number
  charSpaceSbPt?: number
  /** owning section's snapToChars cell pitch (pt) in docs whose sections disagree on it */
  charCellPt?: number
  /** owning section's w:adjustRightInd share (pt) in docs whose sections disagree on it */
  rightIndentPt?: number
  /** translate; dy < 0 pulls content up over vacated column space */
  dx: number
  dy: number
  /** region of its page and column of that region the block starts in
   *  ("region.column", --col-at): which blocks share a column (zoomShifts) */
  at?: string
  /** the w:mirrorIndents share of dx (--mirror-ind-dx, read by the export sheets) */
  mirrorDx?: number
  /** left edge of the block's page on the shared paper (--page-cx); not undone by page-relative anchors */
  pageDx?: number
  /** vertical-text section block (doc-vert-block): writing-mode box, see verticalTextSpecs */
  vertical?: VerticalBlockSpec
  /** paragraph straddling two columns of different widths: a leading float
   *  (doc-col-split-float) rewraps the head or the tail at the narrower width */
  split?: ColumnSplitShape
  /** paragraph cut across the seams of consecutive equal-width columns:
   *  painted as one multicol box (doc-col-cut); needs its anchors */
  cut?: ColumnCutShape
  /** paragraph cut at a page turn of equal-width columns (doc-col-turn); dx is
   *  the tail's column, dy the head's; needs its anchor */
  turn?: ColumnTurnShape
  /** table whose rows run on through several columns (doc-col-table) */
  table?: ColumnTableShape
  /** first block of a page-opening section (doc-sect-page-start: clear floats) */
  sectionPageStart?: true
}

/** elements a table painted through columns holds beside its rows */
export const COLUMN_TABLE_PARTS = '.doc-col-grid, .doc-col-rows-end, .doc-col-fill'
const TABLE_CLASS = 'doc-col-table'
/** height held for the rows of such a table under the canvas zoom (settleColumnFlowHeights) */
const FLOW_ROWS_H = '--ct-rows-h'
const CUT_CLASS = 'doc-col-cut'
const CUT_FLOAT_CLASS = 'doc-col-cut-float'
const TURN_CLASS = 'doc-col-turn'
const TURN_FLOAT_CLASS = 'doc-col-turn-float'

/** the fragment (column part, in reading order) a screen x falls in, and that
 *  fragment's left edge: multicol fragments run left to right; a turned
 *  paragraph's head (fragment 0) sits --turn-f right of its tail (fragment 1) */
function cutFragments(p: HTMLElement): {
  fragOf: (x: number) => number
  leftOf: (f: number) => number
} {
  const box = p.getBoundingClientRect()
  const scale = p.offsetWidth > 0 ? box.width / p.offsetWidth : 1
  const cs = getComputedStyle(p)
  const left0 =
    box.left + ((parseFloat(cs.borderLeftWidth) || 0) + (parseFloat(cs.paddingLeft) || 0)) * scale
  if (p.classList.contains(TURN_CLASS)) {
    const shift = (parseFloat(p.style.getPropertyValue('--turn-f')) || 0) * scale
    return {
      fragOf: (x) => (x >= left0 + shift - 1 ? 0 : 1),
      leftOf: (f) => (f === 0 ? left0 + shift : left0),
    }
  }
  const n = parseFloat(p.style.getPropertyValue('--cut-n')) || 1
  const w = parseFloat(p.style.getPropertyValue('--cut-w')) || p.offsetWidth
  const g = parseFloat(p.style.getPropertyValue('--cut-g')) || 0
  const pitch = Math.max(((w + g) / n) * scale, 1)
  // a head narrower than its fragment starts past the float on its left
  const headFloat = p.querySelector<HTMLElement>(`.${CUT_FLOAT_CLASS}-head`)
  const headInset = (headFloat?.offsetWidth ?? 0) * scale
  return {
    fragOf: (x) => Math.max(0, Math.min(n - 1, Math.floor((x - left0 + 1) / pitch))),
    leftOf: (f) => left0 + f * pitch + (f === 0 ? headInset : 0),
  }
}

interface CutLine {
  frag: number
  top: number
  bottom: number
  /** positions on the line with their caret x (screen px) */
  stops: Array<{ pos: number; left: number }>
}

/**
 * Up/Down inside a paragraph painted across column fragments. Chromium's own
 * line motion loses its way in a multicol box whose later fragments are lifted
 * by a negative margin (Up sticks on a tail line, Down jumps to the line end
 * or out of the paragraph), and across a turned paragraph's page gap the
 * screen x of the head's column is a column off the tail's (the page-gap
 * navigation leaves turned paragraphs to this), so the paragraph's lines are rebuilt from the
 * caret coordinates of its positions (layout reads, no hit test: the next
 * line can be a column and a screen away) and the caret goes to the next or
 * previous line in reading order at the same offset within its fragment; the
 * last head line's Down is the first tail line of the next column. Past the
 * paragraph's first/last line the caret goes to the block painted right
 * above/below in the same column; anything else stays native.
 */
function cutLineMove(view: EditorView, dir: -1 | 1, extend: boolean): boolean {
  const { selection, doc } = view.state
  const $head = selection.$head
  if ($head.depth < 1 || !$head.parent.isTextblock) return false
  const p = view.nodeDOM($head.before(1)) as HTMLElement | null
  if (!p?.classList?.contains(CUT_CLASS) && !p?.classList?.contains(TURN_CLASS)) return false
  const { fragOf, leftOf } = cutFragments(p)
  // where the caret renders: at a wrap the start of the next line (the line
  // after a cut break has no box of its own before it, so never side -1 there)
  const coords = (pos: number): { left: number; top: number; bottom: number } | null => {
    for (const side of [1, -1]) {
      try {
        const c = view.coordsAtPos(pos, side)
        if (Number.isFinite(c.top) && Number.isFinite(c.left) && c.bottom > c.top) return c
      } catch {
        /* try the other side */
      }
    }
    return null
  }
  const from = $head.start(1)
  const to = $head.end(1)
  const lines: CutLine[] = []
  let at = -1
  let caretLeft = 0
  for (let q = from; q <= to; q++) {
    const c = coords(q)
    if (!c) continue
    const frag = fragOf(c.left)
    const mid = (c.top + c.bottom) / 2
    let line = lines.at(-1)
    if (!line || line.frag !== frag || mid < line.top || mid > line.bottom) {
      line = { frag, top: c.top, bottom: c.bottom, stops: [] }
      lines.push(line)
    }
    line.stops.push({ pos: q, left: c.left })
    if (q === $head.pos) {
      at = lines.length - 1
      caretLeft = c.left
    }
  }
  // the line the caret is drawn on: at a soft wrap Chromium draws it at the
  // end of the upper line, while the position measures as the lower line's start
  const domSel = (view.root as Document).getSelection?.()
  if (domSel?.focusNode && domSel.isCollapsed && p.contains(domSel.focusNode)) {
    try {
      const range = document.createRange()
      range.setStart(domSel.focusNode, domSel.focusOffset)
      const r = range.getClientRects()[0]
      if (r && r.height > 0) {
        const mid = (r.top + r.bottom) / 2
        const drawn = lines.findIndex(
          (l) => l.frag === fragOf(r.left) && mid >= l.top - 1 && mid <= l.bottom + 1,
        )
        if (drawn >= 0) {
          at = drawn
          caretLeft = r.left
        }
      }
    } catch {
      /* element-boundary offsets: keep the measured line */
    }
  }
  if (at < 0) return false
  const ti = at + dir
  const target = lines[ti]
  let pos: number | null = null
  if (target) {
    const want = leftOf(target.frag) + (caretLeft - leftOf(lines[at].frag))
    let best = Infinity
    target.stops.forEach((s, i) => {
      // a soft-wrapped line's first position draws at the end of the line
      // above: its first character stands in for the line start
      const wrapStart = i === 0 && ti > 0 && lines[ti - 1].frag === target.frag
      if (wrapStart && target.stops.length > 1) return
      const d = Math.abs(s.left - want)
      if (d < best) {
        best = d
        pos = s.pos
      }
    })
  } else {
    // past the paragraph's first/last line: the block painted right above the
    // head or below the tail in the same column (a page turn stays native)
    const edge = dir < 0 ? lines[at].top : lines[at].bottom
    for (let step = 4; step <= 80 && pos === null; step += 4) {
      const top = edge + dir * step
      // page-gap chrome (header/footer strips) is not text to land in
      const under = (view.root as Document).elementFromPoint?.(caretLeft, top)
      if (
        !under ||
        !view.dom.contains(under) ||
        under.closest('.page-gap, [contenteditable="false"]')
      )
        continue
      const hit = view.posAtCoords({ left: caretLeft, top })
      if (hit && (hit.pos < from - 1 || hit.pos > to + 1)) pos = hit.pos
    }
  }
  if (pos === null) return false
  const $pos = doc.resolve(pos)
  if (!$pos.parent.inlineContent) return false
  const next = extend
    ? TextSelection.create(doc, selection.anchor, pos)
    : TextSelection.create(doc, pos)
  view.dispatch(view.state.tr.setSelection(next).scrollIntoView())
  return true
}

/**
 * A collapsed selection right at a cut is drawn by ProseMirror between the
 * paragraph's children, after the break widget (or a turned paragraph's tail
 * float): Chromium resolves that element boundary to the widget and paints
 * no caret there. Move the DOM caret into the first text of the tail (the
 * same document position).
 *
 * Skipped while the phased stream is still landing: on a dirty DOM every
 * selection read forces a document-wide layout (measured up to ~260 ms per
 * read during streaming, vs ~0 once settled), and the cut the caret sits at
 * is still being painted, so a fix would be undone by the next pass anyway.
 * The first post-stream transaction applies it against a clean DOM.
 */
/** whether the column layout currently paints any cut break or turn float:
 *  without one the DOM selection fix below has nothing to find */
const tailCutCache = new WeakMap<object, boolean>()
function hasTailCut(view: EditorView): boolean {
  const set = key.getState(view.state)
  if (!set || set === DecorationSet.empty) return false
  let hit = tailCutCache.get(set)
  if (hit === undefined) {
    hit =
      set.find(undefined, undefined, (spec) => {
        const k = (spec as { key?: unknown }).key
        return typeof k === 'string' && (k.startsWith('col-cut-') || k.startsWith('col-turn-'))
      }).length > 0
    tailCutCache.set(set, hit)
  }
  return hit
}

function caretIntoTail(view: EditorView): void {
  if (isPhasedContentPending()) return
  const { selection } = view.state
  if (!selection.empty || !view.hasFocus()) return
  // reading the DOM selection forces the document's pending layout (measured
  // up to 923 ms right after a streamed chunk or a pass commit): only look at
  // it when a cut break/turn float is actually painted (typing profile /
  // startup task profile: caretIntoTail 148 calls, 1.8 s, 6 flushes)
  if (!hasTailCut(view)) return
  const domSel = (view.root as Document).getSelection?.()
  const node = domSel?.focusNode
  if (!domSel || !node || node.nodeType !== 1 || !domSel.isCollapsed) return
  const prev = node.childNodes[domSel.focusOffset - 1] as HTMLElement | undefined
  if (!prev?.classList?.contains('doc-col-cut-brk') && !prev?.classList?.contains(TURN_FLOAT_CLASS))
    return
  const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT)
  walker.currentNode = prev
  const text = walker.nextNode()
  if (!text || !node.contains(text)) return
  if (view.posAtDOM(text, 0) !== selection.head) return
  domSel.collapse(text, 0)
}

/** forced column break at a cut: the inline-block ends the head's last line
 *  as an ordinary wrap (it stays justified), the block breaks the column and
 *  its margin lifts the tail onto the column top */
function cutBreakEl(
  liftPx: number,
  tailFloat?: { widthPx: number; heightPx: number },
): HTMLElement {
  const wrap = document.createElement('span')
  wrap.className = 'doc-col-cut-brk'
  wrap.contentEditable = 'false'
  wrap.setAttribute('aria-hidden', 'true')
  wrap.style.setProperty('--cut-lift', `${round2(liftPx)}px`)
  const fill = document.createElement('span')
  fill.className = 'doc-col-cut-fill'
  const brk = document.createElement('span')
  brk.className = 'doc-col-cut-col'
  wrap.append(fill, brk)
  // a tail in a narrower column: the float keeps its lines at that width
  if (tailFloat) wrap.append(cutFloatEl('tail', tailFloat.widthPx, tailFloat.heightPx))
  return wrap
}

/** the float that narrows one part of a paragraph cut between two columns of
 *  different widths (ColumnCutNarrow): left of a narrower head, right of a
 *  narrower tail. A hair shorter than the lines it shapes */
function cutFloatEl(side: 'head' | 'tail', widthPx: number, heightPx: number): HTMLElement {
  const span = document.createElement('span')
  span.className = `${CUT_FLOAT_CLASS} ${CUT_FLOAT_CLASS}-${side}`
  span.contentEditable = 'false'
  span.setAttribute('aria-hidden', 'true')
  span.style.width = `${round2(widthPx)}px`
  span.style.height = `${round2(Math.max(heightPx - 1, 0))}px`
  return span
}

/** editor position of a cut anchor (a text offset, or the slot before an element) */
function anchorPos(view: EditorView, a: { node: Node; charOffset: number }): number | null {
  try {
    if (a.node.nodeType === 3) return view.posAtDOM(a.node, a.charOffset)
    const parent = a.node.parentNode
    if (!parent) return null
    return view.posAtDOM(parent, Array.prototype.indexOf.call(parent.childNodes, a.node))
  } catch {
    return null
  }
}

/** the cut positions strictly inside the paragraph, or null (no realization) */
function cutPositions(
  view: EditorView,
  cut: ColumnCutShape,
  from: number,
  to: number,
): number[] | null {
  if (!cut.anchors || cut.anchors.length !== cut.count - 1) return null
  const out: number[] = []
  for (const a of cut.anchors) {
    const pos = a ? anchorPos(view, a) : null
    if (pos === null || pos <= from + 1 || pos >= to - 1 || pos <= (out.at(-1) ?? 0)) return null
    out.push(pos)
  }
  return out
}

/** a turned paragraph's float: the head one (left, at the paragraph start)
 *  pushes the head lines over into their column, the tail one (right, after
 *  the page gap) keeps the tail lines in theirs. A hair shorter than the lines
 *  it shapes: the page gap's own line must stay clear of both */
function turnFloatEl(side: 'head' | 'tail', heightPx: number, widthPx?: number): HTMLElement {
  const span = document.createElement('span')
  span.className = `${TURN_FLOAT_CLASS} ${TURN_FLOAT_CLASS}-${side}`
  span.contentEditable = 'false'
  span.setAttribute('aria-hidden', 'true')
  span.style.height = `${round2(Math.max(heightPx - 1, 0))}px`
  // columns of different widths: the tail float is not as wide as the shift
  if (widthPx !== undefined) span.style.setProperty('--turn-ft', `${round2(widthPx)}px`)
  return span
}

/** the turn's tail position strictly inside the paragraph, or null */
function turnPosition(
  view: EditorView,
  turn: ColumnTurnShape,
  from: number,
  to: number,
): number | null {
  const pos = turn.pos ?? (turn.anchor ? anchorPos(view, turn.anchor) : null)
  return pos === null || pos <= from + 1 || pos >= to - 1 ? null : pos
}

function turnStyle(turn: ColumnTurnShape): string {
  return (
    `;--turn-f:${round2(turn.shiftPx)}px;--turn-mb:${round2(turn.marginBottomPx)}px` +
    // where the page gap inside starts, from the paragraph's top: left of the
    // head and above this line the box is empty and lies over the other columns
    `;--turn-head:${round2(turn.offsetPx + (turn.gapDropPx ?? 0))}px` +
    (turn.spanPx !== undefined ? `;--turn-span:${round2(turn.spanPx)}px` : '')
  )
}

/** `fill`: the table's own shading, painted behind its rows only */
function tableStyle(t: ColumnTableShape, fill: string): string {
  const px = (name: string, v: number) => `;${name}:${round2(v)}px`
  return (
    `;--ct-n:${t.tracks}` +
    px('--ct-w', t.tracks * t.trackWidthPx + (t.tracks - 1) * t.trackGapPx) +
    px('--ct-g', t.trackGapPx) +
    px('--ct-track-h', t.trackHeightPx) +
    px('--ct-lead', t.leadPx) +
    px('--ct-flow', t.flowPx) +
    px('--ct-tw', t.widthPx) +
    px('--ct-end', t.endPx) +
    (t.rtl ? ';--ct-dir:rtl' : '') +
    (fill ? `;--ct-fill:${fill}` : '')
  )
}

/** a row between two parts of a table. `end` closes the part above: without it
 *  that part's bottom border, shared with the next row, is painted at the top of
 *  the next column. `turn` does the same at a page turn, in the grid slot of the
 *  page gap row, which leaves the grid while the table is painted through columns
 *  (it is placed over the whole page). `open` breaks into the next column, with
 *  the space above the part. */
function seamRowEl(kind: 'end' | 'turn' | 'open', offsetPx = 0): HTMLElement {
  const tr = document.createElement('tr')
  // a `turn` row never sits in the measured table beside the gap row it replaces
  tr.className = `doc-col-seam doc-col-seam-${kind} page-repeat-header${kind === 'turn' ? '' : ' page-gap-inline'}`
  tr.setAttribute('data-gap-row', '')
  tr.contentEditable = 'false'
  tr.setAttribute('aria-hidden', 'true')
  if (offsetPx > 0) tr.style.setProperty('--ct-top', `${round2(offsetPx)}px`)
  tr.appendChild(document.createElement('td')).className = 'doc-col-seam-cell'
  return tr
}

/** the table's column widths for its rows, which form a table box of their own
 *  inside the container: the element's own colgroup no longer reaches them */
function tableGridEl(colsPx: number[]): HTMLElement {
  const group = document.createElement('colgroup')
  group.className = 'doc-col-grid'
  for (const px of colsPx) {
    const col = document.createElement('col')
    col.style.width = `${Math.round(px * 1000) / 1000}px`
    group.appendChild(col)
  }
  return group
}

/** ends the row group above a break: a merged cell that crosses the break stops
 *  there, and its fills carry it on (mergedCellFills) */
function rowGroupEndEl(): HTMLElement {
  const div = document.createElement('div')
  div.className = 'doc-col-rows-end'
  return div
}

/** a merged cell's slot below a break. No <td>: the readers of a row's cells
 *  must not see it */
function mergedFillEl(css: string): HTMLElement {
  const div = document.createElement('div')
  div.className = 'doc-col-fill'
  div.contentEditable = 'false'
  div.setAttribute('aria-hidden', 'true')
  div.style.cssText = css
  return div
}

/** editor positions of the table's rows, null when they are not the ones the
 *  shape was made for */
function tableRowPositions(view: EditorView, t: ColumnTableShape, from: number): number[] | null {
  const node = view.state.doc.nodeAt(from)
  if (node?.type.name !== 'docTable') return null
  const starts: number[] = []
  node.forEach((_row, offset) => starts.push(from + 1 + offset))
  return t.parts.every((p) => p.row < starts.length) ? starts : null
}

function tablePartWidgets(view: EditorView, t: ColumnTableShape, rowsAt: number[]): Decoration[] {
  const at = t.parts.map((p) => rowsAt[p.row])
  const out: Decoration[] = []
  const add = (pos: number, side: number, key: string, toDOM: () => HTMLElement) =>
    out.push(Decoration.widget(pos, toDOM, { side, key, ignoreSelection: true }))
  add(at[0], -0.6, `col-grid-${t.colsPx.map(round2).join(',')}`, () => tableGridEl(t.colsPx))
  for (const [i, fill] of t.fills.entries()) {
    const row = rowsAt[fill.row]
    const node = row === undefined ? null : view.state.doc.nodeAt(row)
    if (!node) continue
    let pos = row + 1
    for (let c = 0; c < Math.min(fill.cell, node.childCount); c++) pos += node.child(c).nodeSize
    add(pos, -1 + (i % 100) * 0.001, `col-fill-${i}-${fill.css}`, () => mergedFillEl(fill.css))
  }
  t.parts.forEach((part, i) => {
    add(at[i], -0.55, `col-rows-end-${i}`, rowGroupEndEl)
    const end = part.turnPage === undefined ? 'end' : 'turn'
    add(at[i], -0.5, `col-seam-${i}-${end}`, () => seamRowEl(end))
    // tracks between the two columns are filled by the row above the part; one
    // more closes that row, or the part's top border shows in them
    const top = (part.breaks - 1) * t.trackHeightPx + part.offsetPx
    add(at[i], -0.4, `col-seam-${i}-${round2(top)}`, () => seamRowEl('open', top))
    if (part.breaks > 1) add(at[i], -0.3, `col-seam-${i}-close`, () => seamRowEl('end'))
    part.headerEls?.forEach((row, n) =>
      add(at[i], -0.1 + n * 0.001, `col-seam-rh-${i}-${n}-${part.headerKey ?? ''}`, () => row),
    )
  })
  return out
}

/** where a table's rows are painted (screen px): the box of its first and last
 *  row for a table painted through several columns, whose element is the
 *  container of all of them, else the element's own box */
export function paintedTableRect(table: HTMLElement): {
  left: number
  top: number
  right: number
  bottom: number
  width: number
} {
  const rows = table.classList.contains(TABLE_CLASS)
    ? Array.from(
        table.querySelectorAll<HTMLElement>(
          ':scope > tbody > tr:not(.page-gap, .page-repeat-header, .doc-col-seam)',
        ),
      )
    : []
  if (rows.length === 0) return table.getBoundingClientRect()
  const head = rows[0].getBoundingClientRect()
  const last = rows[rows.length - 1].getBoundingClientRect()
  return {
    left: head.left,
    top: head.top,
    right: last.right,
    bottom: last.bottom,
    width: head.width,
  }
}

/** bottom of what a block paints (screen px): a table painted through columns
 *  can end lower than the height it keeps in the flow */
export function paintedBlockBottom(el: HTMLElement, box: DOMRect): number {
  return el.classList.contains(TABLE_CLASS)
    ? Math.max(box.bottom, paintedTableRect(el).bottom)
    : box.bottom
}

/** the table's own width (CSS px): of one painted through columns the box is
 *  wider than the table */
export function paintedTableWidth(table: HTMLElement): number {
  if (!table.classList.contains(TABLE_CLASS)) return table.offsetWidth
  return parseFloat(table.style.getPropertyValue('--ct-tw')) || table.offsetWidth
}

/** The rows of a table painted through columns can come out taller than the
 *  page layout measured them (a merged cell cut at a break holds more than its
 *  part of the rows): the table then takes that much more of the flow, so the
 *  text below stays below. Runs in a layout pass, canvas at zoom 1; what the
 *  canvas zoom does to the rows is settleColumnFlowHeights' */
export function syncColumnTableFlow(root: HTMLElement): void {
  const tables = Array.from(root.querySelectorAll<HTMLElement>(`.${TABLE_CLASS}`))
  // a height held for the last zoom would stand in for the rows' own
  for (const table of tables) table.style.removeProperty(FLOW_ROWS_H)
  const grow = tables.map((table) => {
    const end = parseFloat(table.style.getPropertyValue('--ct-end'))
    const box = table.getBoundingClientRect()
    const scale = table.offsetWidth > 0 ? box.width / table.offsetWidth || 1 : 1
    const px = (paintedTableRect(table).bottom - box.top) / scale - end
    return Number.isFinite(px) && Math.abs(px) >= 1 ? `${round2(px)}px` : ''
  })
  tables.forEach((table, i) => {
    if (table.style.getPropertyValue('--ct-grow') === grow[i]) return
    if (grow[i]) table.style.setProperty('--ct-grow', grow[i])
    else table.style.removeProperty('--ct-grow')
  })
}

function cutStyle(cut: ColumnCutShape): string {
  const w = cut.count * cut.lineWidthPx + (cut.count - 1) * cut.gapPx
  return `;--cut-n:${cut.count};--cut-w:${round2(w)}px;--cut-g:${round2(cut.gapPx)}px;--cut-h:${round2(cut.heightPx)}px`
}

const CLIP_CLASS = 'doc-col-clip'

/** only a paragraph of plain text has the corner cut out (doc-col-clip): a
 *  picture or an object anchored in it may sit anywhere, that corner included */
function clipsSafely(el: HTMLElement): boolean {
  return !el.querySelector('img, svg, canvas, video, iframe, object, .doc-protected')
}

const SPLIT_CLASS = 'doc-col-split-float'

function splitFloatEl(style: string): HTMLElement {
  const span = document.createElement('span')
  span.className = SPLIT_CLASS
  span.contentEditable = 'false'
  span.setAttribute('aria-hidden', 'true')
  span.style.cssText = style
  return span
}

const PATCH_PROPS = [
  '--cut-n',
  '--cut-w',
  '--cut-g',
  '--cut-h',
  '--turn-f',
  '--turn-mb',
  '--turn-head',
  '--turn-span',
  '--ct-n',
  '--ct-w',
  '--ct-g',
  '--ct-track-h',
  '--ct-lead',
  '--ct-flow',
  '--ct-tw',
  '--ct-end',
  '--ct-grow',
  '--ct-rows-h',
  '--col-zoom-grow',
  '--col-zoom-dy',
  '--col-zoom-lift',
  '--ct-dir',
  '--ct-fill',
  '--col-w',
  '--col-dx',
  '--col-dy',
  '--col-at',
  '--page-cx',
  '--doc-content-w',
  '--doc-margin-left',
  '--doc-margin-right',
  '--doc-margin-top',
  '--doc-grid-pitch',
  '--doc-char-space',
  '--doc-char-space-sb',
  '--doc-char-snap',
  '--doc-rind-sect',
  '--vert-mb',
  '--vert-tbl-h',
  '--vert-inset',
]

const PATCH_CLASSES = [
  TABLE_CLASS,
  CUT_CLASS,
  TURN_CLASS,
  CLIP_CLASS,
  'doc-col-block',
  'doc-grid-block',
  'doc-grid-nosnap',
  'doc-charspace-block',
  'doc-vert-block',
  'doc-vert-first',
  'doc-vert-tbRl',
  'doc-vert-tbRlV',
  'doc-vert-btLr',
  'doc-vert-table',
  'doc-vert-inset',
  'doc-sect-page-start',
]

/** pitch/charSpace-only specs get an inert marker class: .doc-col-block's
 *  width/transform rules must not touch blocks that only carry their section's
 *  grid pitch or character spacing. Pitch-0 opt-outs use their own class (same
 *  CSS as doc-nosnap): reusing doc-nosnap would trip sectionGridPitchSpecs'
 *  own-opt-out skip on the next pass and let patch cleanup strip a node's own
 *  snapToGrid=0 class. */
function specClass(spec: ColumnBlockSpec, leading = true): string {
  const varsOnly =
    (spec.gridPitchPt !== undefined ||
      spec.charSpacePt !== undefined ||
      spec.charCellPt !== undefined ||
      spec.rightIndentPt !== undefined ||
      spec.marginTopPx !== undefined ||
      spec.sectionPageStart) &&
    spec.widthPx === undefined &&
    spec.contentWPx === undefined &&
    spec.dx === 0 &&
    spec.dy === 0 &&
    !spec.pageDx
  let cls = varsOnly ? 'doc-grid-block' : 'doc-col-block'
  if (spec.gridPitchPt === 0) cls += ' doc-grid-nosnap'
  if (spec.charSpacePt !== undefined) cls += ' doc-charspace-block'
  if (leading && spec.sectionPageStart) cls += ' doc-sect-page-start'
  if (spec.vertical?.table) cls += ' doc-vert-table'
  else if (spec.vertical) {
    cls += ` doc-vert-block doc-vert-${spec.vertical.mode}`
    if (leading && spec.vertical.firstOnPage) cls += ' doc-vert-first'
    if (spec.vertical.insetPx) cls += ' doc-vert-inset'
  }
  return cls
}

/**
 * The page gap inside a paragraph turned from a page's last column to the next
 * page's first, set for the paragraph's display box. Its metrics were read in
 * the measuring state, with the paragraph at its previous pass's column
 * translate and column width; on the canvas it sits at the tail's column
 * (spec.dx) and spans shiftPx further right, so the gap's paper bleed moves by
 * the translate change and gives the extra width back on the right. It pulls
 * the head's lift less than the page's vacated stacked space (turnPull):
 * translated with the head, it lands where a block gap would, and the tail
 * below it at its own page top. Other dx sources (mirrored pages) never meet
 * a turn: pagination does not turn paragraphs there.
 */
export function turnGap(
  gap: PageGapSpec,
  spec: { el: HTMLElement; dx: number },
  turn: ColumnTurnShape,
): void {
  const el = spec.el
  const curDx = el.classList.contains('doc-col-block')
    ? parseFloat(el.style.getPropertyValue('--col-dx')) || 0
    : 0
  const move = spec.dx - curDx
  gap.metrics = {
    ...gap.metrics,
    marginLeft: gap.metrics.marginLeft + move,
    marginRight: gap.metrics.marginRight - move - (turn.spanPx ?? turn.shiftPx),
  }
  gap.turnPull = (gap.pullUp ?? 0) - turn.liftPx
  // the gap sits this far below the head's last line: a shorter last column
  // ends above the page's other columns
  turn.gapDropPx = Math.max(0, -gap.turnPull)
  // the gap was placed at the tail start: its position outlives the text
  // nodes the new gap widgets split (the anchor's node may be replaced)
  if ('pos' in gap) turn.pos = gap.pos
}

/** Rebuild the column-layout decorations (an empty list clears them). */
export function setColumnLayout(
  view: EditorView,
  specs: ColumnBlockSpec[],
  batch?: LayoutBatch,
): void {
  const decos: Decoration[] = []
  const positions = new TopLevelPositions(view)
  const styleOf = new Map<HTMLElement, { style: string; cls: string }>()
  const splitOf = new Map<HTMLElement, string>()
  for (const spec of specs) {
    if (spec.split)
      splitOf.set(
        spec.el,
        splitFloatStyle(
          spec.split.floatPx,
          spec.split.heightPx,
          spec.split.insetPx,
          spec.split.rtl,
        ),
      )
    const range = positions.of(spec.el)
    // a turn realizes only with its tail start placed inside the paragraph;
    // otherwise (and for a paragraph split off it) the block keeps the head's column
    const turnAt = range && spec.turn ? turnPosition(view, spec.turn, range.from, range.to) : null
    // a cut whose head is the narrower part starts that much left of the head's column
    const cutNarrow = spec.cut?.narrow
    const plainDx = spec.turn
      ? spec.dx + spec.turn.shiftPx
      : cutNarrow?.side === 'head'
        ? spec.dx + cutNarrow.widthPx
        : spec.dx
    const styleWith = (dx: number) =>
      (spec.widthPx !== undefined ? `--col-w:${round2(spec.widthPx)}px;` : '') +
      (spec.contentWPx !== undefined
        ? `--doc-content-w:${round2(spec.contentWPx)}px;--doc-margin-left:${round2(spec.marginLeftPx ?? 0)}px;--doc-margin-right:${round2(spec.marginRightPx ?? 0)}px;`
        : '') +
      (spec.marginTopPx !== undefined ? `--doc-margin-top:${round2(spec.marginTopPx)}px;` : '') +
      (spec.gridPitchPt !== undefined
        ? `--doc-grid-pitch:${spec.gridPitchPt > 0 ? `${round2(spec.gridPitchPt)}pt` : '0.0001px'};`
        : '') +
      (spec.charSpacePt !== undefined ? `--doc-char-space:${round4(spec.charSpacePt)}pt;` : '') +
      (spec.charSpaceSbPt !== undefined
        ? `--doc-char-space-sb:${round4(spec.charSpaceSbPt)}pt;`
        : '') +
      (spec.charCellPt !== undefined
        ? `--doc-char-snap:${charCellSpacingCss(spec.charCellPt)};`
        : '') +
      (spec.rightIndentPt !== undefined ? `--doc-rind-sect:${round2(spec.rightIndentPt)}pt;` : '') +
      (spec.pageDx ? `--page-cx:${round2(spec.pageDx)}px;` : '') +
      (spec.mirrorDx ? `--mirror-ind-dx:${round2(spec.mirrorDx)}px;` : '') +
      (spec.vertical ? `--vert-mb:${round2(spec.vertical.marginBottomPx)}px;` : '') +
      (spec.vertical?.table ? `--vert-tbl-h:${round2(spec.vertical.table.heightPx)}px;` : '') +
      (spec.vertical?.insetPx ? `--vert-inset:${round2(spec.vertical.insetPx)}px;` : '') +
      `--col-dx:${round2(dx)}px;--col-dy:${round2(spec.dy)}px` +
      (spec.at ? `;${COLUMN_AT}:${spec.at}` : '')
    // a cut realizes only with every break placed inside the paragraph
    const cuts = range && spec.cut ? cutPositions(view, spec.cut, range.from, range.to) : null
    const tableAt = range && spec.table ? tableRowPositions(view, spec.table, range.from) : null
    const style = styleWith(turnAt !== null || cuts ? spec.dx : plainDx)
    // the empty corner of a turned paragraph's box is cut out of it
    const clip = turnAt !== null && clipsSafely(spec.el) ? ` ${CLIP_CLASS}` : ''
    const cls = tableAt
      ? `${specClass(spec)} ${TABLE_CLASS}`
      : cuts
        ? `${specClass(spec)} ${CUT_CLASS}`
        : turnAt !== null
          ? `${specClass(spec)} ${TURN_CLASS}${clip}`
          : specClass(spec)
    const ownStyle =
      tableAt && spec.table
        ? style + tableStyle(spec.table, spec.el.style.backgroundColor)
        : cuts && spec.cut
          ? style + cutStyle(spec.cut)
          : turnAt !== null && spec.turn
            ? style + turnStyle(spec.turn)
            : style
    styleOf.set(spec.el, { style: ownStyle, cls })
    if (!range) continue
    const { from, to } = range
    // Vertical placements and split-column floats depend on measured block
    // extents. Leave them on the existing mapping/pagination path instead of
    // copying stale coordinates or a float shape onto newly split paragraphs.
    // A cut's multicol box or a turn is never carried: a paragraph split off
    // it is whole, in the column holding its top.
    const plainStyle = turnAt !== null || cuts ? styleWith(plainDx) : style
    const continuation =
      spec.vertical || spec.split ? undefined : { class: specClass(spec, false), style: plainStyle }
    decos.push(
      columnDecoration(
        from,
        to,
        { class: cls, style: ownStyle },
        continuation,
        cuts || turnAt !== null ? { class: specClass(spec), style: plainStyle } : undefined,
      ),
    )
    if (tableAt && spec.table) decos.push(...tablePartWidgets(view, spec.table, tableAt))
    if (turnAt !== null && spec.turn) {
      const { headPx, tailPx, tailFloatPx } = spec.turn
      decos.push(
        Decoration.widget(from + 1, () => turnFloatEl('head', headPx), {
          side: -1,
          key: `col-turn-head-${round2(headPx)}`,
          ignoreSelection: true,
          marks: [],
        }),
        // after the page gap widget at the same position (side -1): the float
        // must start below the gap's line
        Decoration.widget(turnAt, () => turnFloatEl('tail', tailPx, tailFloatPx), {
          side: -0.5,
          key: `col-turn-tail-${round2(tailPx)}-${tailFloatPx === undefined ? '' : round2(tailFloatPx)}`,
          ignoreSelection: true,
          marks: [],
        }),
      )
    }
    if (cuts && spec.cut) {
      const lifts = spec.cut.liftsPx
      const narrow = spec.cut.narrow
      if (narrow?.side === 'head')
        decos.push(
          Decoration.widget(from + 1, () => cutFloatEl('head', narrow.widthPx, narrow.heightPx), {
            side: -1,
            key: `col-cut-head-${round2(narrow.widthPx)}-${round2(narrow.heightPx)}`,
            ignoreSelection: true,
            marks: [],
          }),
        )
      cuts.forEach((pos, i) => {
        const lift = lifts[i] ?? 0
        const tailFloat = narrow?.side === 'tail' && i === 0 ? narrow : undefined
        decos.push(
          Decoration.widget(pos, () => cutBreakEl(lift, tailFloat), {
            side: -1,
            key: `col-cut-${round2(lift)}${tailFloat ? `-${round2(tailFloat.widthPx)}-${round2(tailFloat.heightPx)}` : ''}`,
            ignoreSelection: true,
            // outside the run's mark spans: a block nested in an inline box
            // loses its margin at the forced break (Chromium truncates it)
            marks: [],
          }),
        )
      })
    }
    const split = splitOf.get(spec.el)
    if (split)
      decos.push(
        Decoration.widget(from + 1, () => splitFloatEl(split), {
          side: -1,
          key: `col-split-${split}`,
          ignoreSelection: true,
        }),
      )
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = key.getState(view.state)
  if (!prev || !sameCols(prev, next)) {
    if (batch) batch.set(key, next)
    else view.dispatch(view.state.tr.setMeta(key, next).setMeta('addToHistory', false))
  }
  if (batch) batch.then(() => patchNodeViews(view, styleOf, splitOf))
  else patchNodeViews(view, styleOf, splitOf)
}

/**
 * custom NodeViews (protected blocks etc.) don't apply node decorations — patch
 * their DOM directly, observer paused so PM never re-parses the mutation (same
 * technique as the phantom-rowspan sync). Re-applied by every remeasure pass.
 */
function patchNodeViews(
  view: EditorView,
  styleOf: Map<HTMLElement, { style: string; cls: string }>,
  splitOf: Map<HTMLElement, string>,
): void {
  // ---- diagnostic (GOAL 22): phase attribution of the re-apply ----
  const pT0 = performance.now()
  let pScanMs = 0
  let pSplitMs = 0
  let pStyleMs = 0
  const pEnd = () => {
    if (typeof window === 'undefined') return
    const d = ((window as unknown as { __pnDiag?: Array<Record<string, unknown>> }).__pnDiag ??= [])
    d.push({
      scanMs: pScanMs,
      splitMs: pSplitMs,
      styleMs: pStyleMs,
      totalMs: Math.round(performance.now() - pT0),
      styleN: styleOf.size,
      splitN: splitOf.size,
    })
  }
  // ---------------------------------------------------------------------------
  const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
  obs?.stop()
  try {
    const tScan0 = performance.now()
    const patched = Array.from(
      view.dom.querySelectorAll<HTMLElement>('[data-col-patch]'),
    ) as HTMLElement[]
    const splitEls = Array.from(
      view.dom.querySelectorAll<HTMLElement>(`[data-col-split-patch] > .${SPLIT_CLASS}`),
    ) as HTMLElement[]
    pScanMs = Math.round(performance.now() - tScan0)
    for (const el of patched) {
      if (styleOf.has(el)) continue
      el.removeAttribute('data-col-patch')
      el.classList.remove(...PATCH_CLASSES)
      for (const p of PATCH_PROPS) el.style.removeProperty(p)
    }
    // split floats the widget decoration could not place (atomic node views)
    const tSplit0 = performance.now()
    for (const el of splitEls) {
      const host = el.parentElement as HTMLElement
      if (splitOf.get(host) === el.style.cssText) continue
      el.remove()
      host.removeAttribute('data-col-split-patch')
    }
    for (const [el, style] of splitOf) {
      if (el.querySelector(`:scope > .${SPLIT_CLASS}`)) continue
      el.setAttribute('data-col-split-patch', '1')
      el.insertBefore(splitFloatEl(style), el.firstChild)
    }
    pSplitMs = Math.round(performance.now() - tSplit0)
    const tStyle0 = performance.now()
    for (const [el, { style, cls }] of styleOf) {
      const classes = cls.split(' ')
      if (classes.every((c) => el.classList.contains(c)) && !el.hasAttribute('data-col-patch'))
        continue
      el.setAttribute('data-col-patch', '1')
      el.classList.add(...classes)
      const parts = style.split(';')
      for (const p of PATCH_PROPS) el.style.removeProperty(p)
      for (const part of parts) {
        const i = part.indexOf(':')
        if (i > 0) el.style.setProperty(part.slice(0, i), part.slice(i + 1))
      }
    }
    pStyleMs = Math.round(performance.now() - tStyle0)
  } finally {
    obs?.start()
    pEnd()
  }
}

const FLOW_TABLES = `:scope > table.doc-col-block:not(.${TABLE_CLASS})`
const FLOW_COLUMN_TABLES = `:scope > table.${TABLE_CLASS}`
const FLOW_H = '--col-flow-h'
/** how much more of the flow a table painted through columns takes under the
 *  zoom, its last rows having come out taller (settleColumnFlowHeights) */
const ZOOM_GROW = '--col-zoom-grow'
/** what takes a block in a later column back to its slot when a table earlier
 *  on its page came out taller under the zoom (zoomShifts) */
const ZOOM_DY = '--col-zoom-dy'
/** on a paragraph that runs on into the next column: how much further its
 *  tails are lifted, to stay at their column's top */
const ZOOM_LIFT = '--col-zoom-lift'
const COLUMN_AT = '--col-at'
const PAGE_TURN = '.page-gap:not(.page-gap-carry)'
const regionOf = (at: string) => at.slice(0, at.indexOf('.'))

/**
 * How far a block's height under the canvas zoom is from its height at zoom 1
 * (px at zoom 1): a table that comes out shorter is held at its zoom-1 height
 * (its rows share the difference); one that comes out taller cannot be made
 * shorter, and the flow below it moves down by `tallerPx` (zoomShifts).
 */
export function flowHeightFix(
  at1Px: number,
  zoomedPx: number,
  zoom: number,
): { heightPx?: number; tallerPx?: number } {
  if (!(zoom > 0) || !(at1Px > 0) || !(zoomedPx > 0)) return {}
  const short = at1Px - zoomedPx / zoom
  if (short > 0.05) return { heightPx: round2(at1Px) }
  if (short < -LOWER_MIN_PX) return { tallerPx: round2(-short) }
  return {}
}

/** rows that end less than this below their laid-out end are left alone (px at zoom 1) */
const LOWER_MIN_PX = 0.25

/** node DOM styled outside ProseMirror: the observer is paused so the
 *  mutation is never re-parsed (as patchNodeViews does) */
function unobserved(view: EditorView, write: () => void): void {
  const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
  obs?.stop()
  try {
    write()
  } finally {
    obs?.start()
  }
}

/** heights of the tables painted into columns as the last layout pass left
 *  them at zoom 1: of a table in one column its own, of a table painted through
 *  several columns its rows' (columnTableRowsHeight) */
const flowAt1 = new WeakMap<HTMLElement, number>()
/** where the last row of a table painted through columns ends, from the top of
 *  the element, at zoom 1 */
const rowsEndAt1 = new WeakMap<HTMLElement, number>()

/** the rows of a table, without the rows the page layout adds */
function tableRows(table: HTMLElement): HTMLElement[] {
  return Array.from(
    table.querySelectorAll<HTMLElement>(
      ':scope > tbody > tr:not(.page-gap, .page-repeat-header, .doc-col-seam)',
    ),
  )
}

/** The height the rows of a table painted through columns take in their
 *  tracks, the rows between the parts included (px at zoom 1). The element's
 *  own height says nothing about them: it is the one the page layout gave it. */
function columnTableRowsHeight(table: HTMLElement, zoom: number): number {
  let px = 0
  for (const tr of Array.from(table.querySelectorAll<HTMLElement>(':scope > tbody > tr'))) {
    // a page gap row lies over the paper, out of the tracks
    if (tr.classList.contains('page-gap')) continue
    // a row between two parts may be cut by its track: it is as tall as it was told to be
    const seam = tr.classList.contains('doc-col-seam') ? tr.firstElementChild : null
    px += seam
      ? parseFloat(getComputedStyle(seam).height) || 0
      : tr.getBoundingClientRect().height / zoom
  }
  return px
}

/** take the corrections off: a held height would stand in for the table's own */
export function clearColumnFlowFixes(view: EditorView): void {
  const pm = view.dom as HTMLElement
  const held = Array.from(
    pm.querySelectorAll<HTMLElement>(
      ':scope > [style*="--col-flow-"], :scope > [style*="--ct-rows-h"], :scope > [style*="--col-zoom-"]',
    ),
  )
  if (held.length === 0) return
  unobserved(view, () => {
    for (const el of held)
      for (const name of [FLOW_H, FLOW_ROWS_H, ZOOM_GROW, ZOOM_DY, ZOOM_LIFT])
        el.style.removeProperty(name)
  })
}

/**
 * A table whose rows came out taller under the zoom takes that much more of
 * the flow: the blocks below it in its column move down with it, and so do the
 * page band, the footnotes and the footer at the foot of its page, which
 * therefore ends that much lower. Everything else on the page moved with the
 * flow too and is taken back to its slot here: the columns after the table
 * still start at the top of the page's text area, and a section below the
 * columns starts under the lowest of them.
 *
 * `taller`: how far below its laid-out end each table's last row ends (px at
 * zoom 1). Returns what each block needs: --col-zoom-dy, its painted place
 * against the flow (never positive), and for a paragraph that runs on into the
 * next column --col-zoom-lift, which keeps its tails at their column's top.
 * A column is a run of blocks with one --col-at; the lift alone cannot tell a
 * section below from a tallest last column. Blocks without one are read from
 * their lift. A page turn ends it all: the pages after it moved as a whole.
 * A table painted through columns is left where the flow puts it. Reads only.
 */
export function zoomShifts(
  pm: HTMLElement,
  taller: Map<HTMLElement, number>,
): Array<[HTMLElement, typeof ZOOM_DY | typeof ZOOM_LIFT, number]> {
  const out: Array<[HTMLElement, typeof ZOOM_DY | typeof ZOOM_LIFT, number]> = []
  // how far the flow has moved down on this page, and how far the blocks at
  // this point of their column are meant to stand below their slots
  let page = 0
  let column = 0
  // the same at the top of the section's columns, and at the foot of its lowest column so far
  let top = 0
  let lowest = 0
  let columnAt = ''
  let columnDy = ''
  let columnDx = 0
  // after a table painted through columns; `at` is unknown once it has turned a page
  let under: { row: DOMRect; px: number; at: string } | null = null
  const turn = () => {
    page = column = top = lowest = 0
    under = null
  }
  const nextColumn = (dx: number, below: boolean) => {
    lowest = Math.max(lowest, column)
    // a section below the columns starts under the lowest of them
    if (below) top = lowest
    column = top
    columnDx = dx
  }
  for (const el of Array.from(pm.children) as HTMLElement[]) {
    if (el.classList.contains('page-gap')) {
      // the spacer a float leaves at a page top is no page turn
      if (!el.classList.contains('page-gap-carry')) turn()
      continue
    }
    if (!el.classList.contains('doc-col-block')) continue
    const through = el.classList.contains(TABLE_CLASS)
    const at = el.style.getPropertyValue(COLUMN_AT)
    const dy = el.style.getPropertyValue('--col-dy')
    const dx = parseFloat(el.style.getPropertyValue('--col-dx')) || 0
    if (under) {
      // the block after a table painted through columns: under its last rows,
      // at the top of the next column, or in a section below
      const { row, px, at: tableAt }: { row: DOMRect; px: number; at: string } = under
      under = null
      const box = el.getBoundingClientRect()
      const shared = Math.min(box.right, row.right) - Math.max(box.left, row.left)
      // a section below can start right under the table's last rows
      const nextRegion = at !== '' && tableAt !== '' && regionOf(at) !== regionOf(tableAt)
      column = px
      if (!nextRegion && box.top >= row.top && shared > Math.min(box.width, row.width) / 2)
        columnDx = dx
      else nextColumn(dx, nextRegion || box.top >= row.bottom)
      columnAt = at
      columnDy = dy
    } else if (page > 0 && !through && (at || columnAt ? at !== columnAt : dy !== columnDy)) {
      nextColumn(dx, at && columnAt ? regionOf(at) !== regionOf(columnAt) : dx <= columnDx + 0.5)
      columnAt = at
      columnDy = dy
    }
    if (page > 0 && !through) {
      const shift = round2(column - page)
      if (Math.abs(shift) > 0.01) out.push([el, ZOOM_DY, shift])
      const lift = round2(column - top)
      if (lift > 0.01 && el.classList.contains(CUT_CLASS)) out.push([el, ZOOM_LIFT, lift])
    }
    const more = taller.get(el) ?? 0
    if (through) {
      // it is left where the flow puts it, so the block under its last rows
      // stands as low as the flow has moved; a table that turns a page starts
      // the count again on the page it ends on
      const turned = el.querySelector(':scope > tbody > tr.page-gap') !== null
      if (turned) turn()
      page += more
      const rows = page > 0 ? tableRows(el) : []
      if (rows.length > 0)
        under = {
          row: rows[rows.length - 1].getBoundingClientRect(),
          px: page,
          at: turned ? '' : at,
        }
      continue
    }
    if (more > 0) {
      if (page === 0) {
        columnAt = at
        columnDy = dy
        columnDx = dx
      }
      column += more
      page += more
    }
    // the page turns inside this block: what follows moved as a whole
    if (page > 0 && (el.classList.contains(TURN_CLASS) || el.querySelector(PAGE_TURN))) turn()
  }
  return out
}

/** End of a layout pass, canvas still at zoom 1 and back in the display
 *  state: remember how tall each table painted into columns is there. */
export function recordColumnFlowHeights(view: EditorView): void {
  clearColumnFlowFixes(view)
  const pm = view.dom as HTMLElement
  for (const el of Array.from(pm.querySelectorAll<HTMLElement>(FLOW_TABLES)))
    flowAt1.set(el, el.getBoundingClientRect().height)
  for (const el of Array.from(pm.querySelectorAll<HTMLElement>(FLOW_COLUMN_TABLES))) {
    flowAt1.set(el, columnTableRowsHeight(el, 1))
    rowsEndAt1.set(el, paintedTableRect(el).bottom - el.getBoundingClientRect().top)
  }
}

/**
 * The column translates are computed from a layout at zoom 1, but under the
 * canvas zoom Chromium snaps every border to whole device pixels: a table row
 * comes out a fraction of a pixel shorter (or, below one device pixel, taller)
 * than it was measured, a table of twenty rows several pixels, and every
 * column after it on the page is translated by an offset that no longer
 * matches the flow - it starts above the page's text area, or below it.
 * Blocks that stack in one flow never show this; columns do. Each table
 * painted into columns is compared with its recorded height at zoom 1: one
 * that came out shorter keeps that height in the flow (a table painted through
 * several columns already does; there the rows are held, so each part ends
 * where the layout put the text below it). One that came out taller takes the
 * difference out of the flow below it, and the other columns of its page are
 * taken back to their slots (zoomShifts). Runs after a layout pass has put
 * the zoom back and whenever the zoom changes (no pass runs then: the layout
 * at zoom 1 is the same).
 *
 * Returns whether a table took room in the flow: the pages below it then
 * stand lower than the layout at zoom 1 has them, and what is drawn per page
 * from that layout (page borders, line numbers, column rules) is to be drawn
 * again from the canvas.
 */
export function settleColumnFlowHeights(view: EditorView, zoom: number): boolean {
  clearColumnFlowFixes(view)
  if (!(zoom > 0) || Math.abs(zoom - 1) < 0.0001) return false
  const pm = view.dom as HTMLElement
  // read every height before the first write: one layout, not one per table
  const held: Array<[HTMLElement, number]> = []
  const rows: Array<[HTMLElement, number]> = []
  // rows that came out taller stay as they are: nothing makes a row shorter.
  // The flow below them makes room instead (zoomShifts)
  const taller = new Map<HTMLElement, number>()
  for (const el of Array.from(pm.querySelectorAll<HTMLElement>(FLOW_TABLES))) {
    const h1 = flowAt1.get(el)
    if (h1 === undefined) continue
    const fix = flowHeightFix(h1, el.getBoundingClientRect().height, zoom)
    if (fix.heightPx !== undefined) held.push([el, fix.heightPx])
    else if (fix.tallerPx !== undefined) taller.set(el, fix.tallerPx)
  }
  for (const el of Array.from(pm.querySelectorAll<HTMLElement>(FLOW_COLUMN_TABLES))) {
    const h1 = flowAt1.get(el)
    if (h1 === undefined) continue
    if (h1 - columnTableRowsHeight(el, zoom) > 0.05) {
      rows.push([el, round2(h1)])
      continue
    }
    const end1 = rowsEndAt1.get(el)
    if (end1 === undefined) continue
    const end = (paintedTableRect(el).bottom - el.getBoundingClientRect().top) / zoom
    if (end - end1 > LOWER_MIN_PX) taller.set(el, round2(end - end1))
  }
  const shifts = taller.size > 0 ? zoomShifts(pm, taller) : []
  if (held.length === 0 && rows.length === 0 && taller.size === 0) return false
  unobserved(view, () => {
    for (const [el, px] of held) el.style.setProperty(FLOW_H, `${px}px`)
    for (const [el, px] of rows) el.style.setProperty(FLOW_ROWS_H, `${px}px`)
    for (const [el, px] of taller)
      if (el.classList.contains(TABLE_CLASS)) el.style.setProperty(ZOOM_GROW, `${px}px`)
    for (const [el, name, px] of shifts) el.style.setProperty(name, `${px}px`)
  })
  return taller.size > 0
}

const round2 = (n: number) => Math.round(n * 100) / 100
const round4 = (n: number) => Math.round(n * 10000) / 10000

function sameCols(a: DecorationSet, b: DecorationSet): boolean {
  const fa = a.find()
  const fb = b.find()
  if (fa.length !== fb.length) return false
  const sig = (d: Decoration) => `${d.from}-${d.to}-${(d.spec as { key?: string }).key ?? ''}`
  const sa = fa.map(sig).sort()
  const sb = fb.map(sig).sort()
  return sa.every((s, i) => s === sb[i])
}
