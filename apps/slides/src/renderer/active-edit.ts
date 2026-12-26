import type { EditParagraph } from '../shared/ipc'
import type { ActionCtx, EditSelection, TextPos } from './action-context'
import { moveByLine } from './caret-line'
import { isMac } from './platform-modifiers'

/**
 * If a text box/table is still being edited on ⌘S/close-save, blur first so the
 * overlay commits (blur→commitEdit), and save only after the commit lands —
 * otherwise we save pre-edit content and get a dirty-close prompt again.
 */
export async function flushActiveEdit(ctx: ActionCtx): Promise<void> {
  const active = document.activeElement as HTMLElement | null
  // A SmartArt item being edited in place keeps its text on blur. Its write is waited for
  // whether the blur happens here or already happened (Enter, a click elsewhere): a save
  // that starts before the write has landed would otherwise store the old text.
  const inline = !!active?.matches?.(INLINE_EDITOR)
  if (inline) active!.blur()
  if (inlineCommit) await inlineCommit.catch(() => undefined)
  if (inline) return
  if (!active?.isContentEditable) return
  active.blur()
  await editCommitted(ctx)
}

const INLINE_EDITOR = '.smartart-inline-edit'
let inlineCommit: Promise<unknown> | null = null

/** A shape, table cell or SmartArt text edit is open, or its commit is still on the way */
export function hasOpenEdit(ctx: ActionCtx): boolean {
  return !!(ctx.editing || ctx.editingCell) || !!inlineCommit || inSmartArtItem()
}

/** Focus is in a SmartArt item edited in place */
export function inSmartArtItem(): boolean {
  return !!document.activeElement?.matches?.(INLINE_EDITOR)
}

/** The SmartArt item being edited in place and what is picked in its text, to go back into it */
export function smartArtItemEdit():
  { sourceId: string; path: number[]; caret: [number, number] } | undefined {
  const el = document.activeElement
  if (!(el instanceof HTMLTextAreaElement) || !el.matches(INLINE_EDITOR)) return undefined
  const sourceId = el.dataset.smartartSource
  const path = (el.dataset.smartartInline ?? '').split('.').map(Number)
  if (!sourceId || !path.every((n) => Number.isInteger(n))) return undefined
  return { sourceId, path, caret: [el.selectionStart, el.selectionEnd] }
}

/** The item's editor mounts on a later render with all its text picked: put the caret back */
export async function restoreSmartArtCaret(
  path: readonly number[],
  [start, end]: readonly [number, number],
): Promise<void> {
  const at = `${INLINE_EDITOR}[data-smartart-inline="${path.join('.')}"]`
  let el: HTMLTextAreaElement | null = null
  for (let i = 0; i < 20 && !(el = document.querySelector(at)); i++) {
    await new Promise((r) => setTimeout(r, 25))
  }
  if (!el) return
  // after the editor's own focus and select-all
  await new Promise((r) => setTimeout(r, 0))
  el.focus()
  el.setSelectionRange(Math.min(start, el.value.length), Math.min(end, el.value.length))
}

/** The write of an in-place SmartArt text edit, so a save started meanwhile waits for it */
export function trackInlineCommit(write: Promise<unknown>): void {
  inlineCommit = write
  void write
    .catch(() => undefined)
    .then(() => {
      if (inlineCommit === write) inlineCommit = null
    })
}

/** Resolves once a text edit whose editor has already blurred has committed */
export async function editCommitted(ctx: ActionCtx): Promise<void> {
  for (let i = 0; i < 40 && ctx.editingActiveRef.current; i++) {
    await new Promise((r) => setTimeout(r, 50))
  }
}

const EDITOR = '.slide-text-editor'

/**
 * Characters before the caret in the open text edit, to put it back after re-entering.
 * An equation has no characters of its own and counts as one, so a caret after it is
 * told from one before it.
 */
export function caretOffset(): number | undefined {
  const sel = window.getSelection()
  const root = sel?.focusNode?.parentElement?.closest(EDITOR)
  if (!sel?.focusNode || !root) return undefined
  const before = document.createRange()
  before.selectNodeContents(root)
  before.setEnd(sel.focusNode, sel.focusOffset)
  return charsIn(before)
}

/** The re-opened editor mounts on the next render with its caret at the end: move it back */
export async function restoreCaret(offset: number): Promise<void> {
  let root: Element | null = null
  for (let i = 0; i < 20 && !(root = document.querySelector(EDITOR)); i++) {
    await new Promise((r) => setTimeout(r, 25))
  }
  if (root) placeCaret(root, offset)
}

const isEquation = (n: Node): n is HTMLElement =>
  n instanceof HTMLElement && n.dataset.equation != null

/** The place after `offset` characters of `scope`; null when its text is shorter */
function pointAt(scope: Element, offset: number): [Node, number] | null {
  const walker = document.createTreeWalker(scope, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) =>
      n.parentElement?.closest('[data-equation]')
        ? NodeFilter.FILTER_REJECT
        : n.nodeType === Node.TEXT_NODE || isEquation(n)
          ? NodeFilter.FILTER_ACCEPT
          : NodeFilter.FILTER_SKIP,
  })
  let left = offset
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (isEquation(n)) {
      if (left > 1) {
        left -= 1
        continue
      }
      const at = [...n.parentNode!.childNodes].indexOf(n as ChildNode)
      return [n.parentNode!, left === 1 ? at + 1 : at]
    }
    const len = n.textContent?.length ?? 0
    if (left <= len) return [n, left]
    left -= len
  }
  return null
}

/** Puts the caret after `offset` characters of an editor's text */
function placeCaret(root: Element, offset: number): void {
  const point = pointAt(root, offset)
  if (point) window.getSelection()?.collapse(...point)
}

/** What is selected in the open text edit, from where to where, to select it again after re-entering */
export function editSelection(): EditSelection | undefined {
  const sel = window.getSelection()
  const root = sel?.focusNode && editorAround(sel.focusNode)
  if (!root || !sel.anchorNode || !root.contains(sel.anchorNode)) return undefined
  return {
    anchor: textPos(root, sel.anchorNode, sel.anchorOffset),
    focus: textPos(root, sel.focusNode!, sel.focusOffset),
  }
}

const editorAround = (n: Node): Element | null | undefined =>
  (n instanceof Element ? n : n.parentElement)?.closest(EDITOR)

function textPos(root: Element, node: Node, offset: number): TextPos {
  if (node === root) {
    const last = root.children.length - 1
    return offset > last ? { para: Math.max(last, 0), at: Infinity } : { para: offset, at: 0 }
  }
  const para = [...root.children].findIndex((p) => p.contains(node))
  // text typed into an empty editor sits in it directly, before any paragraph
  const from = root.children[para] ?? root
  const before = document.createRange()
  before.selectNodeContents(from)
  before.setEnd(node, offset)
  return { para: Math.max(para, 0), at: charsIn(before) }
}

export const charsIn = (range: Range): number =>
  range.toString().length + range.cloneContents().querySelectorAll('[data-equation]').length

/** Selects in an editor what `editSelection` read; a place its text no longer has becomes its end */
export function placeSelection(root: Element, { anchor, focus }: EditSelection): void {
  const point = ({ para, at }: TextPos): [Node, number] => {
    const paragraph = root.children[para]
    const scope = paragraph ?? root
    const end = document.createRange()
    end.selectNodeContents(scope)
    const all = charsIn(end)
    return pointAt(scope, paragraph ? Math.min(at, all) : all) ?? [scope, 0]
  }
  window.getSelection()?.setBaseAndExtent(...point(anchor), ...point(focus))
}

/** The text editor once it has filled, taken focus and placed its caret; null if it never does */
export async function openedEditor(): Promise<HTMLElement | null> {
  for (let i = 0; i < 100; i++) {
    const root = document.querySelector<HTMLElement>(EDITOR)
    if (root?.childElementCount && document.activeElement === root) return root
    await new Promise((r) => setTimeout(r, 10))
  }
  return null
}

type HeldKey = Pick<KeyboardEvent, 'key' | 'shiftKey' | 'altKey' | 'ctrlKey'>
type EditorKey = (e: HeldKey, root: HTMLElement) => unknown

/** Option on the Mac, Ctrl elsewhere: an arrow or a deletion goes further */
const further = (e: HeldKey): boolean => (isMac ? e.altKey : e.ctrlKey)

/** Moves the caret, or the end of the selection with Shift, as the browser does for the same key */
const move =
  (direction: string, by: 'character' | 'lineboundary'): EditorKey =>
  (e) => {
    const sel = window.getSelection()
    const alter = e.shiftKey ? 'extend' : 'move'
    // Option means nothing to Home and End
    if (!further(e) || (isMac && by === 'lineboundary')) return sel?.modify(alter, direction, by)
    sel?.modify(alter, direction, by === 'character' ? 'word' : 'documentboundary')
  }

/** The up and down keys, as the text editor and the browser share them */
const line =
  (direction: 'backward' | 'forward'): EditorKey =>
  (e, root) => {
    if (!isMac || !further(e))
      return moveByLine(root, direction, e.shiftKey, further(e) ? 'paragraph' : 'line')
    const sel = window.getSelection()
    if (e.shiftKey) return sel?.modify('extend', direction, 'paragraph')
    // macOS goes to the edge of the paragraph, and from there to the edge of the next one
    sel?.modify('move', direction, 'character')
    sel?.modify('move', direction, 'paragraphboundary')
  }

const erase =
  (command: string, direction: string): EditorKey =>
  (e) => {
    const sel = window.getSelection()
    if (further(e) && sel?.isCollapsed) sel.modify('extend', direction, 'word')
    document.execCommand(command)
  }

/** Keys the editor answers itself */
const asPressed: EditorKey = ({ key, shiftKey }, root) =>
  root.dispatchEvent(
    new KeyboardEvent('keydown', { key, shiftKey, bubbles: true, cancelable: true }),
  )

/** Editing keys that do something else to a selected shape: delete it, move it, select its text */
const HELD_KEYS: Record<string, EditorKey | undefined> = {
  Backspace: erase('delete', 'backward'),
  Delete: erase('forwardDelete', 'forward'),
  Enter: (e, root) => (e.shiftKey ? asPressed(e, root) : document.execCommand('insertParagraph')),
  Tab: asPressed,
  ArrowLeft: move('left', 'character'),
  ArrowRight: move('right', 'character'),
  ArrowUp: line('backward'),
  ArrowDown: line('forward'),
  Home: move('backward', 'lineboundary'),
  End: move('forward', 'lineboundary'),
}

/** The field that keeps typing now, while an input method is in the middle of a word there */
let composingIn: HTMLElement | null = null

/** Runs `enter`, which takes the focus, once no word is being composed: that would cut it short */
export function afterComposition(enter: () => void): void {
  if (composingIn) composingIn.addEventListener('compositionend', enter, { once: true })
  else enter()
}

/** What is kept while the text edit is closed for a change, for the text opened again */
interface Held {
  run: (root: HTMLElement) => unknown
  /** a step of the history: taken even when the text does not open again */
  step?: boolean
}

interface HeldTyping {
  /** Stops keeping and types what was kept into the editor that opened again, if one did */
  release: (root: HTMLElement | null) => void
  /** Keeps something to do next, unless the focus is in a field of its own */
  keep: (...next: Held[]) => boolean
}

/** The text edit closed for a change now, if one is */
let holding: HeldTyping | null = null

/**
 * Undo or redo pressed while the text edit is closed for a change waits until it is open
 * again: its text may be what the step is about. False when no edit is closed.
 */
export const holdHistoryStep = (run: () => unknown): boolean => !!holding?.keep({ run, step: true })

/** Whether typing is kept now, for a text edit closed for a change */
export const isTypingHeld = (): boolean => !!holding?.keep()

/**
 * Keeps what is typed while the text edit is closed for a change. The shape alone is
 * selected then, and a character typed on it would replace its whole text. An unseen
 * field takes the focus meanwhile, for an input method needs one to compose in.
 */
function holdTyping(caret?: DOMRect): HeldTyping {
  const held: Held[] = []
  const field = document.createElement('textarea')
  field.tabIndex = -1
  field.setAttribute('aria-hidden', 'true')
  // where the caret was: an input method shows its candidates there
  field.style.cssText = `position:fixed;left:${caret?.left ?? 0}px;top:${caret?.top ?? 0}px;width:1px;height:${caret?.height || 1}px;padding:0;border:0;opacity:0;pointer-events:none;resize:none`
  const take = (): void => {
    const text = field.value
    field.value = ''
    if (text) held.push({ run: () => document.execCommand('insertText', false, text) })
  }
  field.addEventListener('compositionstart', () => (composingIn = field))
  field.addEventListener('compositionend', () => {
    composingIn = null
    take()
  })
  // text that comes without a key of its own: pasted, dictated, picked from a palette
  field.addEventListener('input', () => {
    if (!composingIn) take()
  })

  // a field or a button that has the focus keeps its keys
  const elsewhere = (): boolean => {
    const at = document.activeElement
    return !!at && at !== document.body && at !== field && !at.closest(EDITOR)
  }
  const onKey = (e: KeyboardEvent): void => {
    if (elsewhere()) return
    // the key that starts an input method's composition is not composing yet: it says 229
    if (e.metaKey || e.isComposing || e.keyCode === 229) return
    const character = e.key.length === 1
    const editorKey = HELD_KEYS[e.key]
    if (!character && !editorKey) return
    // Option types characters on the Mac, as AltGr does elsewhere
    const chord = character
      ? !e.getModifierState('AltGraph') && (e.ctrlKey || (e.altKey && !isMac))
      : isMac
        ? e.ctrlKey
        : e.altKey
    if (chord) return
    e.preventDefault()
    e.stopImmediatePropagation()
    const { key, shiftKey, altKey, ctrlKey } = e
    held.push({
      run: (root) =>
        editorKey
          ? editorKey({ key, shiftKey, altKey, ctrlKey }, root)
          : document.execCommand('insertText', false, key),
    })
  }
  // gone to a field elsewhere: what was typed before is not for the text any more
  const onFocus = (e: FocusEvent): void => {
    if (e.target === field || (e.target instanceof Element && e.target.closest(EDITOR))) return
    held.length = 0
  }
  window.addEventListener('keydown', onKey, true)
  window.addEventListener('focusin', onFocus, true)
  if (!document.activeElement || document.activeElement === document.body) {
    document.body.append(field)
    field.focus({ preventScroll: true })
  }
  const typing: HeldTyping = {
    keep: (...next) => {
      if (elsewhere()) return false
      held.push(...next)
      return true
    },
    release: (root) => {
      window.removeEventListener('keydown', onKey, true)
      window.removeEventListener('focusin', onFocus, true)
      if (composingIn === field) composingIn = null
      if (holding === typing) holding = null
      field.remove()
      for (let next = held.shift(); next; next = held.shift()) {
        if (root) next.run(root)
        else if (next.step) next.run(document.body)
        // a step of the history closed the edit again: the rest waits for that
        if (holding) holding.keep(...held.splice(0))
      }
    },
  }
  holding = typing
  return typing
}

/**
 * Applies a change to the shape whose text is open. The change redraws the shape, and a
 * text edit left open over it would be rebuilt from the saved text: so the typed text is
 * committed first, the change applied, and the same text edit opened again with the same
 * text selected and with what was typed meanwhile. The reader never leaves the text
 * box. `change` says whether there is still a text to go back into.
 */
async function aroundOpenEdit(
  ctx: () => ActionCtx,
  change: () => Promise<boolean> | boolean,
  reopened?: (root: HTMLElement) => void,
): Promise<void> {
  const sourceId = ctx().editing?.sourceId
  const selection = sourceId ? editSelection() : undefined
  const caret = selection && window.getSelection()?.getRangeAt(0).getBoundingClientRect?.()
  // a pick that took focus has already blurred the editor: its commit is in flight
  const flushed = flushActiveEdit(ctx())
  const typing = sourceId ? holdTyping(caret) : undefined
  let root: HTMLElement | null = null
  try {
    await flushed
    await editCommitted(ctx())
    const stays = await change()
    // an empty new text box is discarded by the commit: nothing to go back into
    if (!sourceId || !stays || !ctx().findNodeCtx(sourceId)) return
    ctx().startEdit(sourceId, undefined, selection)
    do root = await openedEditor()
    while (!root && composingIn)
    if (root) reopened?.(root)
  } finally {
    typing?.release(root)
  }
}

/** Wraps a shape-level change picked from the ribbon, for one made while the shape's text is open. */
export function afterActiveEdit<A extends unknown[]>(
  ctx: () => ActionCtx,
  run: (...args: A) => unknown,
): (...args: A) => void {
  return (...args) =>
    void aroundOpenEdit(ctx, async () => {
      await run(...args)
      return true
    })
}

/** Ends a paragraph in the text as `textOf` gives it */
const PARAGRAPH = '\u2029'

/** The text of an editor, an equation as one character, as `TextPos` counts them */
const textOf = (root: HTMLElement): string =>
  [...root.children]
    .map((p) => {
      const copy = p.cloneNode(true) as Element
      copy.querySelectorAll('[data-equation]').forEach((e) => e.replaceWith('\ufffc'))
      return copy.textContent ?? ''
    })
    .join(PARAGRAPH)

/**
 * Where the caret goes when a step turned `before` into `after`: behind what came back, or to
 * where what went was. `caret` tells which of several like letters it was, typing being put
 * back at the caret and taken away in front of it. Undefined when the text is the same.
 */
export function caretAfterStep(before: string, after: string, caret: number): number | undefined {
  if (before === after) return undefined
  const at = caret + after.length - before.length
  const from = Math.min(caret, at)
  if (
    from >= 0 &&
    before.slice(0, from) === after.slice(0, from) &&
    before.slice(caret) === after.slice(at)
  )
    return at
  const shorter = Math.min(before.length, after.length)
  let head = 0
  while (head < shorter && before[head] === after[head]) head++
  let tail = 0
  while (tail < shorter - head && before.at(-1 - tail) === after.at(-1 - tail)) tail++
  return after.length - tail
}

/** How many characters of `textOf` are in front of the caret; at the end without one */
function caretIn(root: HTMLElement): number {
  const paragraphs = textOf(root).split(PARAGRAPH)
  const { para, at } = editSelection()?.focus ?? { para: paragraphs.length - 1, at: Infinity }
  return (
    paragraphs.slice(0, para).reduce((sum, p) => sum + p.length + PARAGRAPH.length, 0) +
    Math.min(at, paragraphs[para]?.length ?? 0)
  )
}

/**
 * Where the caret goes when a step is taken the other way next, by the text and what becomes of
 * it. The caret may be anywhere by then, and among like words the texts do not tell the place.
 */
const wayBack = new Map<string, number>()
const stepKey = (sourceId: string, before: string, after: string): string =>
  [sourceId, before, after].join('\0').replaceAll('\u00a0', ' ')

/** For a change that is no step of the open text's history: from there on like steps are others */
export function forgetWayBack(): void {
  wayBack.clear()
}

/** Keeps for the way back that `before` became `after` with the caret `at` */
function keepWayBack(sourceId: string, before: string, after: string, at: number): void {
  const back = caretAfterStep(after, before, at)
  if (back !== undefined) wayBack.set(stepKey(sourceId, after, before), back)
}

function placeAfterStep(root: HTMLElement, sourceId: string, before: string, caret: number): void {
  const after = textOf(root)
  const key = stepKey(sourceId, before, after)
  const at = wayBack.get(key) ?? caretAfterStep(before, after, caret)
  wayBack.delete(key)
  if (at === undefined) return
  keepWayBack(sourceId, before, after, at)
  const paragraphs = after.slice(0, at).split(PARAGRAPH)
  const pos = { para: paragraphs.length - 1, at: paragraphs[paragraphs.length - 1]!.length }
  placeSelection(root, { anchor: pos, focus: pos })
}

/** What each redo would bring back in the open text, the first one first. Leaves the text as it is. */
function undoneTyping(
  root: HTMLElement,
  sourceId: string,
  read: (root: HTMLElement) => EditParagraph[],
): EditParagraph[][] {
  const steps: EditParagraph[][] = []
  let text = textOf(root)
  for (let html = root.innerHTML; document.execCommand('redo') && root.innerHTML !== html;) {
    html = root.innerHTML
    steps.push(read(root))
    const before = text
    text = textOf(root)
    // redone in the text itself, the caret is behind what came back
    wayBack.set(stepKey(sourceId, before, text), caretIn(root))
  }
  for (const _ of steps) document.execCommand('undo')
  return steps
}

/**
 * Undo or redo while a text is open: what was typed in it goes first, and once there is no
 * more of that, the deck's own last step, a style picked meanwhile for one. The text stays
 * open. `deckStep` says whether the object is still there afterwards. Opened again, the text
 * no longer knows what was typed and taken back in it: `deckStep` is given that, to keep in
 * the deck's own history for redo.
 */
export function historyInEdit(
  ctx: () => ActionCtx,
  kind: 'undo' | 'redo',
  deckStep: (undone: EditParagraph[][]) => Promise<boolean>,
  read: (root: HTMLElement) => EditParagraph[],
): void {
  const root = document.activeElement?.closest<HTMLElement>(EDITOR)
  const before = root?.innerHTML
  document.execCommand(kind)
  const sourceId = ctx().editing?.sourceId
  if (!root || root.innerHTML !== before || !sourceId) return
  const selection = editSelection()
  const undone = kind === 'undo' ? undoneTyping(root, sourceId, read) : []
  if (undone.length && selection) placeSelection(root, selection)
  const text = textOf(root)
  const caret = caretIn(root)
  void aroundOpenEdit(
    ctx,
    // leaving a new text box without a word in it takes the box away: that was the step to undo
    () => !!ctx().findNodeCtx(sourceId) && deckStep(undone),
    (again) => placeAfterStep(again, sourceId, text, caret),
  )
}
