import { charCellSpacingCss } from '../char-grid'
import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import { splitFloatStyle } from '../pagination-lines'
import type {
  ColumnCutShape,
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
 * Mixed-column canvas layout (documents whose sections disagree on column
 * count/width, so the uniform whole-page CSS multicol path can't apply).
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
  /** first block of a page-opening section (doc-sect-page-start: clear floats) */
  sectionPageStart?: true
}

const CUT_CLASS = 'doc-col-cut'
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
  return {
    fragOf: (x) => Math.max(0, Math.min(n - 1, Math.floor((x - left0 + 1) / pitch))),
    leftOf: (f) => left0 + f * pitch,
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
function caretIntoTail(view: EditorView): void {
  if (isPhasedContentPending()) return
  const { selection } = view.state
  if (!selection.empty || !view.hasFocus()) return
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
function cutBreakEl(liftPx: number): HTMLElement {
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
  return wrap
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
function turnFloatEl(side: 'head' | 'tail', heightPx: number): HTMLElement {
  const span = document.createElement('span')
  span.className = `${TURN_FLOAT_CLASS} ${TURN_FLOAT_CLASS}-${side}`
  span.contentEditable = 'false'
  span.setAttribute('aria-hidden', 'true')
  span.style.height = `${round2(Math.max(heightPx - 1, 0))}px`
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
  return `;--turn-f:${round2(turn.shiftPx)}px;--turn-mb:${round2(turn.marginBottomPx)}px`
}

function cutStyle(cut: ColumnCutShape): string {
  const w = cut.count * cut.lineWidthPx + (cut.count - 1) * cut.gapPx
  return `;--cut-n:${cut.count};--cut-w:${round2(w)}px;--cut-g:${round2(cut.gapPx)}px;--cut-h:${round2(cut.heightPx)}px`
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
  '--col-w',
  '--col-dx',
  '--col-dy',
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
  CUT_CLASS,
  TURN_CLASS,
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
    marginRight: gap.metrics.marginRight - move - turn.shiftPx,
  }
  gap.turnPull = (gap.pullUp ?? 0) - turn.liftPx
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
    const plainDx = spec.turn ? spec.dx + spec.turn.shiftPx : spec.dx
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
      `--col-dx:${round2(dx)}px;--col-dy:${round2(spec.dy)}px`
    const style = styleWith(turnAt !== null ? spec.dx : plainDx)
    // a cut realizes only with every break placed inside the paragraph
    const cuts = range && spec.cut ? cutPositions(view, spec.cut, range.from, range.to) : null
    const cls = cuts
      ? `${specClass(spec)} ${CUT_CLASS}`
      : turnAt !== null
        ? `${specClass(spec)} ${TURN_CLASS}`
        : specClass(spec)
    const ownStyle =
      cuts && spec.cut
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
    const plainStyle = turnAt !== null ? styleWith(plainDx) : style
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
    if (turnAt !== null && spec.turn) {
      const { headPx, tailPx } = spec.turn
      decos.push(
        Decoration.widget(from + 1, () => turnFloatEl('head', headPx), {
          side: -1,
          key: `col-turn-head-${round2(headPx)}`,
          ignoreSelection: true,
          marks: [],
        }),
        // after the page gap widget at the same position (side -1): the float
        // must start below the gap's line
        Decoration.widget(turnAt, () => turnFloatEl('tail', tailPx), {
          side: -0.5,
          key: `col-turn-tail-${round2(tailPx)}`,
          ignoreSelection: true,
          marks: [],
        }),
      )
    }
    if (cuts && spec.cut) {
      const lifts = spec.cut.liftsPx
      cuts.forEach((pos, i) => {
        const lift = lifts[i] ?? 0
        decos.push(
          Decoration.widget(pos, () => cutBreakEl(lift), {
            side: -1,
            key: `col-cut-${round2(lift)}`,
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
