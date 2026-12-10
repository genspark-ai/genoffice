import type { ActionCtx } from './action-context'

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
  return (
    before.toString().length + before.cloneContents().querySelectorAll('[data-equation]').length
  )
}

/** The re-opened editor mounts on the next render with its caret at the end: move it back */
export async function restoreCaret(offset: number): Promise<void> {
  let root: Element | null = null
  for (let i = 0; i < 20 && !(root = document.querySelector(EDITOR)); i++) {
    await new Promise((r) => setTimeout(r, 25))
  }
  if (!root) return
  const isEquation = (n: Node) => n instanceof HTMLElement && n.dataset.equation != null
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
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
      const range = document.createRange()
      if (left === 1) range.setStartAfter(n)
      else range.setStartBefore(n)
      range.collapse(true)
      const sel = window.getSelection()
      sel?.removeAllRanges()
      sel?.addRange(range)
      return
    }
    const len = n.textContent?.length ?? 0
    if (left <= len) {
      window.getSelection()?.collapse(n, left)
      return
    }
    left -= len
  }
}

/**
 * Wraps a shape-level change picked from the ribbon. The change redraws the
 * shape, and a text edit left open over it would be rebuilt from the saved
 * text: so the typed text is committed first, the change applied, and the same
 * text edit opened again at the caret. The reader stays in the text box, as in
 * PowerPoint.
 */
export function afterActiveEdit<A extends unknown[]>(
  ctx: () => ActionCtx,
  run: (...args: A) => unknown,
): (...args: A) => void {
  return (...args) => {
    const sourceId = ctx().editing?.sourceId
    const caret = sourceId ? caretOffset() : undefined
    // a pick that took focus has already blurred the editor: its commit is in flight
    void flushActiveEdit(ctx())
      .then(() => editCommitted(ctx()))
      .then(() => run(...args))
      .then(() => {
        // an empty new text box is discarded by the commit: nothing to go back into
        if (!sourceId || !ctx().findNodeCtx(sourceId)) return
        ctx().startEdit(sourceId)
        if (caret !== undefined) return restoreCaret(caret)
      })
  }
}
