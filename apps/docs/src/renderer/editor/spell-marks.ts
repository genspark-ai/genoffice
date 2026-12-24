/**
 * Misspelled words shown on the page as Word shows them: a red wavy line. The
 * browser's own markers only appear beside typing, so the words a file came
 * with had none; these are drawn by us with the CSS Custom Highlight API,
 * which leaves the page's DOM, the saved file and the layout alone.
 */
import { Extension } from '@tiptap/core'
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { pageHighlight } from './page-highlight'
import { spellIgnoreOnceKey, spellingDismissed, spellWordAt } from './spell-menu'
import { wordsOfBlock, type SpellWord } from './spell-walk'

export interface SpellMarksState {
  active: boolean
  /** the word being typed: it is checked once the caret leaves it */
  typing: { from: number; to: number } | null
  /** bumped when the dictionary changed and the page is to be read again */
  epoch: number
}

type SpellMarksMeta = { active: boolean } | { refresh: true }

export const spellMarksKey = new PluginKey<SpellMarksState>('spellMarks')
export const SPELL_HIGHLIGHT = 'docs-spelling'
/** how far past the window the marks are kept up, in document positions */
const AROUND = 6000
const MOST = 2000

const verdicts = new Map<string, boolean>()
const lookedUp = (word: string): boolean => {
  let wrong = verdicts.get(word)
  if (wrong === undefined) {
    wrong = window.desktop?.spellIsMisspelled?.(word) ?? false
    verdicts.set(word, wrong)
  }
  return wrong
}
/** what the dictionary says of a word, remembered until it changes */
export const spellVerdict = lookedUp

/** where one lookup is a round trip out of the page, the words not met yet are asked about together */
export function learnVerdicts(words: Iterable<string>): void {
  const many = window.desktop?.spellAreMisspelled
  if (!many) return
  const unknown = [...new Set(words)].filter((word) => !verdicts.has(word))
  if (!unknown.length) return
  many(unknown).forEach((wrong, i) => verdicts.set(unknown[i], wrong))
}

/** how far outside the window a text box still gets its lines, in pixels */
const NEAR_PX = 1200
const nearWindow = (el: HTMLElement): boolean => {
  const box = el.getBoundingClientRect()
  return box.bottom >= -NEAR_PX && box.top <= window.innerHeight + NEAR_PX
}

type BlockWord = { at: number; length: number; word: string }
const wordsByBlock = new WeakMap<PmNode, BlockWord[]>()

function blockWords(block: PmNode): BlockWord[] {
  let words = wordsByBlock.get(block)
  if (!words) {
    const found: SpellWord[] = []
    wordsOfBlock(block, 0, found)
    words = found.map((w) => ({ at: w.from, length: w.to - w.from, word: w.word }))
    wordsByBlock.set(block, words)
  }
  return words
}

function eachMarkWord(
  state: EditorState,
  from: number,
  to: number,
  misspelled: (word: string) => boolean,
  visit: (block: PmNode, blockPos: number, word: BlockWord) => void,
): void {
  const marks = spellMarksKey.getState(state)
  if (!marks?.active) return
  let count = 0
  const end = Math.min(to, state.doc.content.size)
  const typing = marks.typing
  state.doc.nodesBetween(Math.max(from, 0), end, (node, pos) => {
    if (!node.isTextblock) return count < MOST
    for (const w of blockWords(node)) {
      const word = { from: pos + w.at, to: pos + w.at + w.length, word: w.word }
      if (word.to < from || word.from > end || count >= MOST) continue
      if (typing && word.from <= typing.to && word.to >= typing.from) continue
      if (!misspelled(w.word) || spellingDismissed(state, word)) continue
      count++
      visit(node, pos, w)
    }
    return false
  })
}

/** the words between two positions that get a line: misspelled, not set aside, not being typed */
export function spellMarkWords(
  state: EditorState,
  from: number,
  to: number,
  misspelled: (word: string) => boolean = lookedUp,
): SpellWord[] {
  const out: SpellWord[] = []
  eachMarkWord(state, from, to, misspelled, (_block, pos, w) =>
    out.push({ from: pos + w.at, to: pos + w.at + w.length, word: w.word }),
  )
  return out
}

/** whether everything the change put in lies inside that word, as typing and deleting in it do; a paste of several words, a rewrite of the document, formatting and edits elsewhere do not */
function editedInside(tr: Transaction, word: { from: number; to: number }): boolean {
  let touched = false
  let inside = true
  tr.mapping.maps.forEach((map, i) => {
    const rest = tr.mapping.slice(i + 1)
    map.forEach((_oldStart, _oldEnd, newStart, newEnd) => {
      touched = true
      if (rest.map(newStart, -1) < word.from || rest.map(newEnd, 1) > word.to) inside = false
    })
  })
  return touched && inside
}

function apply(tr: Transaction, prev: SpellMarksState): SpellMarksState {
  const meta = tr.getMeta(spellMarksKey) as SpellMarksMeta | undefined
  let next = prev
  if (meta && 'active' in meta) next = { ...next, active: meta.active }
  if (meta && 'refresh' in meta) next = { ...next, epoch: next.epoch + 1 }
  const { empty, head } = tr.selection
  let typing = next.typing
  const word = tr.docChanged && empty ? spellWordAt(tr.doc, head) : null
  if (word && editedInside(tr, word)) {
    typing = { from: word.from, to: word.to }
  } else if (typing) {
    // what is put in beside the word, such as the space that ends it, is not part of it
    const from = tr.mapping.map(typing.from, 1)
    const to = tr.mapping.map(typing.to, -1)
    const left = !empty || head < from || head > to
    // a break put inside the word leaves two words: neither is the one that was being typed
    const held = left || !tr.docChanged ? null : spellWordAt(tr.doc, from)
    const whole = !tr.docChanged || (held?.from === from && held.to === to)
    typing =
      left || !whole ? null : from === typing.from && to === typing.to ? typing : { from, to }
  }
  return typing === next.typing ? next : { ...next, typing }
}

/** the part of the page the scrolling pane shows, in window coordinates */
function shownBox(view: EditorView): { top: number; bottom: number; left: number; right: number } {
  const page = view.dom.getBoundingClientRect()
  let top = Math.max(page.top, 0)
  let bottom = Math.min(page.bottom, window.innerHeight)
  for (let el = view.dom.parentElement; el; el = el.parentElement) {
    const flow = getComputedStyle(el).overflowY
    if (flow !== 'auto' && flow !== 'scroll') continue
    const pane = el.getBoundingClientRect()
    top = Math.max(top, pane.top)
    bottom = Math.min(bottom, pane.bottom)
  }
  return { top, bottom, left: page.left, right: page.right }
}

/** the first position found walking from `y` in steps of `step`: a gap between pages holds none */
function posNear(view: EditorView, box: ReturnType<typeof shownBox>, y: number, step: number) {
  const width = box.right - box.left
  for (let at = y; at > box.top && at < box.bottom; at += step)
    for (const part of [0.5, 0.25, 0.75]) {
      const found = view.posAtCoords({ left: box.left + width * part, top: at })
      if (found) return found.pos
    }
  return undefined
}

export type SpellSpan = { from: number; to: number }

/** the positions the window shows, with room around them; undefined where that cannot be told */
function shownSpan(view: EditorView): SpellSpan | undefined {
  try {
    const box = shownBox(view)
    const first = posNear(view, box, box.top + 2, 24)
    const last = posNear(view, box, box.bottom - 2, -24)
    if (first === undefined || last === undefined) return undefined
    return { from: Math.min(first, last) - AROUND, to: Math.max(first, last) + AROUND }
  } catch {
    return undefined
  }
}

/** where a position of the old document is in the new one, read off the two; undefined inside the changed part */
function positionsAfterChange(before: PmNode, after: PmNode): (pos: number) => number | undefined {
  const start = before.content.findDiffStart(after.content)
  if (start === null) return (pos) => pos
  let { a, b } = before.content.findDiffEnd(after.content)!
  const overlap = start - Math.min(a, b)
  if (overlap > 0) {
    a += overlap
    b += overlap
  }
  return (pos) => (pos <= start ? pos : pos >= a ? pos + b - a : undefined)
}

/** where the span lies after the document changed; undefined when an end of it is inside the changed part */
export function spanAfterChange(
  span: SpellSpan,
  before: PmNode,
  after: PmNode,
  moved = positionsAfterChange(before, after),
): SpellSpan | undefined {
  const from = moved(span.from)
  const to = moved(span.to)
  return from === undefined || to === undefined ? undefined : { from, to }
}

/** a line on the page; the boundaries it was given tell whether the view has re-rendered the text since */
type Drawn = { range: Range; length: number; sn: Node; so: number; en: Node; eo: number }
/** the lines of one paragraph, by the word's offset in it */
type BlockDrawn = Map<number, Drawn>
/** a paragraph is told by its node and its place: the same node can stand in the document twice */
type BlockEntry = { node: PmNode; words: BlockDrawn }

const intact = (d: Drawn): boolean =>
  d.range.startContainer === d.sn &&
  d.range.startOffset === d.so &&
  d.range.endContainer === d.en &&
  d.range.endOffset === d.eo

const sameSpan = (a: SpellSpan | null, b: SpellSpan | null): boolean =>
  a === b || (!!a && !!b && a.from === b.from && a.to === b.to)

/**
 * Keeps the highlight equal to `spellMarkWords` over the shown span while touching as little
 * as it can: a paragraph the change left alone keeps its ranges, and a pass reads no layout.
 */
function markPainter(view: EditorView, box = false) {
  let live = view
  /** a text box is read whole, and only while it stands near the window */
  let away = box
  let drawn = false
  let blocks = new Map<number, BlockEntry>()
  /** lines of paragraphs inside a changed part: given up at the next pass unless they sit on a word */
  let loose: Drawn[] = []
  let count = 0
  /** null: the whole document, where the window cannot be told */
  let span: SpellSpan | null = null
  let drawnSpan: SpellSpan | null = null
  let measured = false
  /** a word the view had no DOM for is tried again on the next update */
  let pending = false
  let frame = 0

  const clear = () => {
    const highlight = pageHighlight(SPELL_HIGHLIGHT)
    for (const block of blocks.values())
      for (const d of block.words.values()) highlight?.delete(d.range)
    for (const d of loose) highlight?.delete(d.range)
    blocks = new Map()
    loose = []
    count = 0
    pending = false
    drawn = false
    // where a box stands is measured again by the frame pass, not taken from before
    away = box
  }

  const measure = () => {
    if (!box) span = shownSpan(live) ?? span
    measured = true
  }

  const allIntact = (): boolean => {
    for (const block of blocks.values())
      for (const d of block.words.values()) if (!intact(d)) return false
    return true
  }

  const draw = () => {
    const highlight = pageHighlight(SPELL_HIGHLIGHT)
    if (!highlight) return
    const size = live.state.doc.content.size
    const next = new Map<number, BlockEntry>()
    const claimed: BlockDrawn[] = []
    const fresh: { pos: number; at: number; length: number; into: BlockDrawn }[] = []
    let block: PmNode | null = null
    let blockPos = -1
    let old: BlockDrawn | undefined
    let into: BlockDrawn = new Map()
    count = 0
    if (window.desktop?.spellAreMisspelled) {
      const met: string[] = []
      const meet = (word: string) => (met.push(word), false)
      eachMarkWord(live.state, span?.from ?? 0, span?.to ?? size, meet, () => undefined)
      learnVerdicts(met)
    }
    eachMarkWord(live.state, span?.from ?? 0, span?.to ?? size, lookedUp, (node, pos, w) => {
      if (node !== block || pos !== blockPos) {
        block = node
        blockPos = pos
        const entry = blocks.get(pos)
        old = entry?.node === node ? entry.words : undefined
        if (old) {
          blocks.delete(pos)
          claimed.push(old)
        }
        into = new Map()
        next.set(pos, { node, words: into })
      }
      const had = old?.get(w.at)
      if (had && had.length === w.length && intact(had)) {
        old!.delete(w.at)
        into.set(w.at, had)
        count++
      } else fresh.push({ pos: pos + w.at, at: w.at, length: w.length, into })
    })
    const spare = loose
    for (const b of claimed) spare.push(...b.values())
    for (const b of blocks.values()) spare.push(...b.words.values())
    // typing moves the ranges behind the caret along with the text: such a range is the word's already
    const donors = new Map<Node, Map<number, Drawn>>()
    if (fresh.length > 0)
      for (const d of spare) {
        const node = d.range.startContainer
        let at = donors.get(node)
        if (!at) donors.set(node, (at = new Map()))
        at.set(d.range.startOffset, d)
      }
    const kept = new Set<Drawn>()
    pending = false
    for (const word of fresh) {
      try {
        const start = live.domAtPos(word.pos, 1)
        const end = live.domAtPos(word.pos + word.length, -1)
        let d = donors.get(start.node)?.get(start.offset)
        if (
          d &&
          !kept.has(d) &&
          !d.range.collapsed &&
          d.range.endContainer === end.node &&
          d.range.endOffset === end.offset
        ) {
          kept.add(d)
        } else {
          const range = document.createRange()
          range.setStart(start.node, start.offset)
          range.setEnd(end.node, end.offset)
          highlight.add(range)
          d = { range, length: 0, sn: start.node, so: 0, en: end.node, eo: 0 }
        }
        d.length = word.length
        d.sn = start.node
        d.so = start.offset
        d.en = end.node
        d.eo = end.offset
        word.into.set(word.at, d)
        count++
      } catch {
        pending = true
      }
    }
    for (const d of spare) if (!kept.has(d)) highlight.delete(d.range)
    blocks = next
    loose = []
    drawnSpan = span
    drawn = true
  }

  const redraw = () => {
    frame = 0
    if (!spellMarksKey.getState(live.state)?.active) return clear()
    measure()
    if (pending || !sameSpan(span, drawnSpan) || !allIntact()) draw()
  }
  const boxPass = () => {
    frame = 0
    if (!spellMarksKey.getState(live.state)?.active) return clear()
    away = !nearWindow(live.dom)
    if (away) clear()
    else if (!drawn || pending || !allIntact()) draw()
  }
  // scrolling brings other words into the window, and an edit moves the text under it
  const later = () => {
    if (frame) return
    // a box read where it stands and found clean has nothing for scrolling to bring in
    if (box && !away && drawn && count === 0 && !pending) return
    if (count > 0 || spellMarksKey.getState(live.state)?.active)
      frame = requestAnimationFrame(box ? boxPass : redraw)
  }

  return {
    later,
    update(updated: EditorView, prev: EditorState) {
      live = updated
      const state = updated.state
      const marks = spellMarksKey.getState(state)
      if (!marks?.active) return clear()
      if (box && away) return later()
      const was = spellMarksKey.getState(prev)
      const changed = state.doc !== prev.doc
      if (changed) {
        const moved = positionsAfterChange(prev.doc, state.doc)
        const placed = new Map<number, BlockEntry>()
        for (const [pos, entry] of blocks) {
          const now = moved(pos)
          const there = now === undefined ? entry : placed.get(now)
          if (there) loose.push(...there.words.values())
          if (now !== undefined) placed.set(now, entry)
        }
        blocks = placed
        if (was?.active && measured) {
          // no layout is read while typing: the span follows the edit, and the frame measures it again
          const next = span ? spanAfterChange(span, prev.doc, state.doc, moved) : null
          if (next === undefined) measure()
          else span = next
          later()
        }
      }
      if (!was?.active || !measured) measure()
      const same =
        !changed &&
        !pending &&
        marks === was &&
        spellIgnoreOnceKey.getState(state) === spellIgnoreOnceKey.getState(prev) &&
        sameSpan(span, drawnSpan)
      // the view re-renders text nodes without a state change of ours: a range that lost its text is drawn again
      if (!same || !allIntact()) draw()
    },
    destroy() {
      if (frame) cancelAnimationFrame(frame)
      clear()
    },
  }
}

let boxMarksOn = false

export const SpellMarksExtension = Extension.create<{ box: boolean }>({
  name: 'spellMarks',

  addOptions() {
    return { box: false }
  },

  addProseMirrorPlugins() {
    const { box } = this.options
    return [
      new Plugin<SpellMarksState>({
        key: spellMarksKey,
        // a text box is made when its paragraph is drawn: it starts as the switch stands
        state: { init: () => ({ active: box && boxMarksOn, typing: null, epoch: 0 }), apply },
        view(view) {
          const painter = markPainter(view, box)
          document.addEventListener('scroll', painter.later, true)
          window.addEventListener('resize', painter.later)
          // a header moved into a rebuilt page strip gets the focus back: its ranges went with the old strip
          view.dom.addEventListener('focus', painter.later)
          if (box) painter.later()
          return {
            update: painter.update,
            destroy() {
              document.removeEventListener('scroll', painter.later, true)
              window.removeEventListener('resize', painter.later)
              view.dom.removeEventListener('focus', painter.later)
              painter.destroy()
            },
          }
        },
      }),
    ]
  },
})

const send = (editor: Editor, meta: SpellMarksMeta) =>
  editor.view.dispatch(editor.state.tr.setMeta(spellMarksKey, meta).setMeta('addToHistory', false))

/** whether the editor draws its own spelling lines: the body and an open header or footer do */
export const drawsSpellMarks = (editor: Editor): boolean =>
  !editor.isDestroyed && spellMarksKey.getState(editor.state) !== undefined

/** Review > Spelling: the lines show or do not */
export function setSpellMarksActive(editor: Editor, active: boolean): void {
  if (!drawsSpellMarks(editor)) return
  if (spellMarksKey.getState(editor.state)?.active !== active) send(editor, { active })
}

/** the same switch for the text boxes on the page and the ones made later */
export function setBoxSpellMarks(editors: Iterable<Editor>, active: boolean): void {
  boxMarksOn = active
  for (const editor of editors) setSpellMarksActive(editor, active)
}

/** the dictionary changed (a word learned, ignored or reset): every word is looked up again */
export function refreshSpellMarks(...editors: Editor[]): void {
  verdicts.clear()
  for (const editor of editors) if (drawsSpellMarks(editor)) send(editor, { refresh: true })
}
