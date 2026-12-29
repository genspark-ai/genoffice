/**
 * w:textAlignment (Paragraph > Asian Typography > Text Alignment): how runs of
 * different sizes stand on one line. Word (probe 2026-11-18, 9 fonts, 5 size
 * pairs) keeps the tallest run where it is and moves each other run by its
 * font's hhea ascent a and descent d at its size:
 *   top     up by  aBig - a
 *   center  up by  ((aBig - dBig) - (a - d)) / 2
 *   bottom  down by kBig * dBig - k * d   (k = 0.75 for an East Asian font, 0.5 otherwise)
 * The line pitch does not change for one font family, so the move is a
 * relative offset that never re-wraps or re-paginates. A line's tallest run is
 * only known once the paragraph is laid out: the offsets are display-only
 * decorations measured from the DOM.
 */
import { Extension } from '@tiptap/core'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import { columnResizingPluginKey, tableEditingKey } from '@tiptap/pm/tables'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import { rangeSlot } from '../dom-range'
import { DOC_CSS_COMMITTED_EVENT, WRAP_WIDTHS_COMMITTED_EVENT } from './cjk-punct-shrink'
import { tableResizeCursorKey } from './table-resize-cursor'
import { SettledParagraphCache, noteFloatTransaction, structureGeneration } from './settled-measure'

export type TextAlignmentMode = 'top' | 'center' | 'bottom'

export interface RunBox {
  /** font size, px */
  size: number
  /** hhea ascent and descent at that size, px */
  ascent: number
  descent: number
  eastAsian: boolean
}

/** how far up (px, negative = down) a run moves against the line's tallest run */
export function textAlignmentShift(mode: TextAlignmentMode, big: RunBox, run: RunBox): number {
  if (mode === 'top') return big.ascent - run.ascent
  if (mode === 'center') return (big.ascent - big.descent - (run.ascent - run.descent)) / 2
  const k = (box: RunBox) => (box.eastAsian ? 0.75 : 0.5)
  return -(k(big) * big.descent - k(run) * run.descent)
}

const EAST_ASIAN_FACE =
  /sim(sun|hei)|song|hei|kai|fang|ming|mincho|gothic|yahei|jhenghei|pingfang|hiragino|yu ?(mincho|gothic)|meiryo|malgun|batang|gulim|dotum|noto (sans|serif) (cjk|sc|tc|jp|kr)|source han/i

interface TextAlignmentState {
  decos: DecorationSet
  /** counts the transactions that may have moved a glyph */
  gen: number
}

export const textAlignmentKey = new PluginKey<TextAlignmentState>('textAlignment')

const metaName = (key: PluginKey) => (key as unknown as { key: string }).key

/** metas of transactions that only move the selection, the focus or a hover state */
const QUIET_METAS = new Set([
  'pointer',
  'uiEvent',
  'addToHistory',
  'appendedTransaction',
  'focus',
  'blur',
  metaName(columnResizingPluginKey),
  metaName(tableEditingKey),
  metaName(tableResizeCursorKey),
  metaName(textAlignmentKey),
])

/** false for a transaction that leaves every glyph where it is; an unknown meta may be another pass's decorations */
export function mayMoveGlyphs(tr: Transaction): boolean {
  if (tr.docChanged) return true
  const metas = (tr as unknown as { meta: Record<string, unknown> }).meta
  for (const name in metas) if (!QUIET_METAS.has(name)) return true
  return false
}

const charRange = rangeSlot()

interface Shift {
  from: number
  to: number
  up: number
}

const MODES = new Set(['top', 'center', 'bottom'])

class TextAlignmentView {
  private raf = 0
  private lastSig = '[]'
  private canvas = document.createElement('canvas').getContext('2d')
  private boxes = new Map<string, { ascent: number; descent: number }>()
  /** whether a document has any paragraph to align: most have none, and then nothing is measured */
  private aligned = new WeakMap<ProseMirrorNode, boolean>()
  /** the same answer per top-level block: a keystroke only creates a new node for the block it edited */
  private alignedOwn = new WeakMap<ProseMirrorNode, boolean>()
  private resizeObserver?: ResizeObserver
  private width = 0
  // the offsets in place are taken back out of what a pass reads, so one reading settles a paragraph
  private results = new SettledParagraphCache<Shift[]>(
    (shifts, delta) => shifts.map((s) => ({ ...s, from: s.from + delta, to: s.to + delta })),
    () => true,
    false,
  )
  /** every paragraph is read again, not only the ones typed in */
  private full = true
  /** the last pass could not read the layout: the next update of any kind tries again */
  private pending = false
  private structureSeen = -1
  private genSeen: number

  constructor(private view: EditorView) {
    this.genSeen = textAlignmentKey.getState(view.state)?.gen ?? 0
    document.addEventListener(DOC_CSS_COMMITTED_EVENT, this.invalidate)
    document.addEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.invalidate)
    document.fonts?.addEventListener('loadingdone', this.onFonts)
    if (typeof ResizeObserver !== 'undefined') {
      this.resizeObserver = new ResizeObserver(() => {
        if (view.dom.offsetWidth === this.width) return
        this.width = view.dom.offsetWidth
        this.invalidate()
      })
      this.resizeObserver.observe(view.dom)
    }
    this.schedule()
  }

  update(view: EditorView, prevState: EditorState) {
    const gen = textAlignmentKey.getState(view.state)?.gen ?? 0
    const sameDoc = view.state.doc === prevState.doc
    if (sameDoc && gen === this.genSeen && !this.pending) return
    // typing inside one paragraph leaves the others their lines; another
    // pass's decorations or any other edit can re-wrap a paragraph it left alone
    if (gen !== this.genSeen && (sameDoc || structureGeneration() !== this.structureSeen))
      this.full = true
    this.genSeen = gen
    this.schedule()
  }

  destroy() {
    document.removeEventListener(DOC_CSS_COMMITTED_EVENT, this.invalidate)
    document.removeEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.invalidate)
    document.fonts?.removeEventListener('loadingdone', this.onFonts)
    this.resizeObserver?.disconnect()
    if (this.raf) cancelAnimationFrame(this.raf)
  }

  private invalidate = () => {
    this.full = true
    this.schedule()
  }

  // the metrics cached so far may be a fallback face's
  private onFonts = () => {
    this.boxes.clear()
    this.invalidate()
  }

  private hasAligned(doc: ProseMirrorNode): boolean {
    let has = this.aligned.get(doc)
    if (has === undefined) {
      has = false
      for (let i = 0; i < doc.childCount && !has; i++) {
        const block = doc.child(i)
        let own = this.alignedOwn.get(block)
        if (own === undefined) {
          own = false
          const test = (node: ProseMirrorNode): boolean => {
            if (own) return false
            if (!node.isTextblock) return true
            if (MODES.has(node.attrs.textAlignment as string)) own = true
            return false
          }
          if (block.isTextblock) test(block)
          else block.descendants(test)
          this.alignedOwn.set(block, own)
        }
        has = own
      }
      this.aligned.set(doc, has)
    }
    return has
  }

  private schedule = () => {
    if (this.raf) return
    this.raf = requestAnimationFrame(() => {
      this.raf = 0
      this.measure()
    })
  }

  private boxOf(font: string): { ascent: number; descent: number } {
    let box = this.boxes.get(font)
    if (!box) {
      box = { ascent: 0, descent: 0 }
      if (this.canvas) {
        this.canvas.font = font
        const m = this.canvas.measureText('x')
        box = { ascent: m.fontBoundingBoxAscent, descent: m.fontBoundingBoxDescent }
      }
      this.boxes.set(font, box)
    }
    return box
  }

  private measure() {
    const { view } = this
    if (!this.hasAligned(view.state.doc) && this.lastSig === '[]') return
    this.pending = true
    if (!view.dom.isConnected) return
    // PDF export parks the editor subtree: a layout read would lay it out again per print chunk
    if (view.dom.closest('.app.pv-exporting')) return
    const paras: Array<{ node: ProseMirrorNode; pos: number; mode: TextAlignmentMode }> = []
    view.state.doc.descendants((node, pos) => {
      if (!node.isTextblock) return true
      const mode = node.attrs.textAlignment as string | null
      if (mode && MODES.has(mode)) paras.push({ node, pos, mode: mode as TextAlignmentMode })
      return false
    })
    const typed = !this.full
    if (this.full) this.results.clear()
    this.full = false
    this.structureSeen = structureGeneration()
    const measured = this.results.measureAll(
      view,
      paras,
      (para, el) => this.measureParagraph(para.node, para.pos, para.mode, el),
      typed,
    )
    // a paragraph that is not laid out right now keeps the offsets it has
    if (measured.some((m) => m === null)) return
    this.pending = false
    const shifts = (measured as Shift[][]).flat()
    const sig = JSON.stringify(shifts)
    if (sig === this.lastSig) return
    this.lastSig = sig
    const decos = shifts.map((s) =>
      Decoration.inline(s.from, s.to, {
        class: 'doc-ta-shift',
        style: `position:relative;top:${-s.up}px`,
      }),
    )
    view.dispatch(view.state.tr.setMeta(textAlignmentKey, decos).setMeta('addToHistory', false))
  }

  /** null = not laid out right now (hidden, not mounted) */
  private measureParagraph(
    node: ProseMirrorNode,
    pos: number,
    mode: TextAlignmentMode,
    para: HTMLElement,
  ): Shift[] | null {
    const { view } = this
    if (para.offsetWidth === 0) return null
    interface RunStyle {
      font: string
      size: number
      raised: boolean
      ea: boolean
    }
    interface Piece {
      at: number
      dom: Text
      start: number
      length: number
      host: Element
      style: RunStyle
    }
    interface Char extends RunBox {
      at: number
      top: number
      bottom: number
      font: string
    }
    const styles = new Map<Element, RunStyle>()
    const pieces: Piece[] = []
    const fonts = new Set<string>()
    node.forEach((child, offset) => {
      if (!child.isText || !child.text) return
      const from = pos + 1 + offset
      for (let i = 0; i < child.text.length;) {
        const { node: dom, offset: start } = view.domAtPos(from + i, 1)
        if (!(dom instanceof Text) || start >= dom.data.length || !dom.parentElement) {
          i++
          continue
        }
        const length = Math.min(dom.data.length - start, child.text.length - i)
        const host = dom.parentElement
        let style = styles.get(host)
        if (!style) {
          const cs = getComputedStyle(host)
          style = {
            font: `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`,
            size: parseFloat(cs.fontSize) || 0,
            raised: cs.verticalAlign !== 'baseline',
            ea: EAST_ASIAN_FACE.test(cs.fontFamily.split(',')[0]),
          }
          styles.set(host, style)
        }
        // superscript and subscript keep their own position
        if (!style.raised && style.size !== 0) {
          pieces.push({ at: from + i, dom, start, length, host, style })
          fonts.add(style.font)
        }
        i += length
      }
    })
    // one font throughout: no run stands against a taller one, on whichever line
    if (fonts.size < 2) return []
    const zoom = para.getBoundingClientRect().width / para.offsetWidth || 1
    const range = charRange()
    const chars: Char[] = []
    for (const piece of pieces) {
      // the offset this pass applied last time is taken back out
      let applied = 0
      for (let el: Element | null = piece.host; el && el !== para; el = el.parentElement)
        if (el.classList.contains('doc-ta-shift'))
          applied += parseFloat((el as HTMLElement).style.top) || 0
      const box = this.boxOf(piece.style.font)
      for (let k = 0; k < piece.length; k++) {
        range.setStart(piece.dom, piece.start + k)
        range.setEnd(piece.dom, piece.start + k + 1)
        const rect = range.getBoundingClientRect()
        if (rect.height === 0) continue
        chars.push({
          at: piece.at + k,
          top: rect.top / zoom - applied,
          bottom: rect.bottom / zoom - applied,
          font: piece.style.font,
          size: piece.style.size,
          ascent: box.ascent,
          descent: box.descent,
          eastAsian: piece.style.ea,
        })
      }
    }
    const out: Shift[] = []
    let line: Char[] = []
    let lineTop = 0
    let lineBottom = 0
    const flush = () => {
      const big = line.reduce<Char | null>((b, c) => (!b || c.size > b.size ? c : b), null)
      if (!big) return
      for (const c of line) {
        if (c.font === big.font) continue
        const up = Math.round(textAlignmentShift(mode, big, c) * 100) / 100
        if (Math.abs(up) < 0.25) continue
        const last = out[out.length - 1]
        if (last && last.to === c.at && last.up === up) last.to = c.at + 1
        else out.push({ from: c.at, to: c.at + 1, up })
      }
    }
    for (const c of chars) {
      // on one baseline the smaller box lies inside the taller one, whichever comes first
      const overlap = Math.min(c.bottom, lineBottom) - Math.max(c.top, lineTop)
      if (line.length > 0 && overlap > Math.min(c.bottom - c.top, lineBottom - lineTop) / 2) {
        lineTop = Math.min(lineTop, c.top)
        lineBottom = Math.max(lineBottom, c.bottom)
        line.push(c)
        continue
      }
      flush()
      line = [c]
      lineTop = c.top
      lineBottom = c.bottom
    }
    flush()
    return out
  }
}

export const TextAlignmentExtension = Extension.create({
  name: 'textAlignment',
  addProseMirrorPlugins() {
    return [
      new Plugin<TextAlignmentState>({
        key: textAlignmentKey,
        state: {
          init: () => ({ decos: DecorationSet.empty, gen: 0 }),
          apply(tr, old) {
            noteFloatTransaction(tr)
            const meta = tr.getMeta(textAlignmentKey) as Decoration[] | undefined
            let decos = old.decos
            if (meta)
              decos = meta.length > 0 ? DecorationSet.create(tr.doc, meta) : DecorationSet.empty
            else if (tr.docChanged) decos = old.decos.map(tr.mapping, tr.doc)
            const gen = mayMoveGlyphs(tr) ? old.gen + 1 : old.gen
            return decos === old.decos && gen === old.gen ? old : { decos, gen }
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)?.decos
          },
        },
        view: (view) => new TextAlignmentView(view),
      }),
    ]
  },
})
