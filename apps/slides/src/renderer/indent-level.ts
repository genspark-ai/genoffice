/**
 * Tab / Shift+Tab in the text edit overlay (PowerPoint): every paragraph the selection touches
 * moves one list level in or out. The level is written on commit; the margin is only the
 * in-edit hint.
 */
const MAX_LEVEL = 8

export function shiftIndentLevel(root: HTMLElement, range: Range | null, delta: 1 | -1): void {
  if (!range) return
  // a selection that ends before the first character of a paragraph (triple-click) leaves it out
  const endsAtStartOf = (d: HTMLElement): boolean => {
    if (
      range.collapsed ||
      !d.textContent ||
      !d.contains(range.endContainer) ||
      d.contains(range.startContainer)
    )
      return false
    const head = document.createRange()
    head.setStart(d, 0)
    head.setEnd(range.endContainer, range.endOffset)
    return head.toString() === ''
  }
  const blocks = Array.from(root.querySelectorAll<HTMLElement>('div')).filter(
    (d) => !d.querySelector('div') && range.intersectsNode(d) && !endsAtStartOf(d),
  )
  for (const blk of blocks) {
    const cur = parseInt(blk.dataset.level ?? '0', 10) || 0
    const next = Math.max(0, Math.min(MAX_LEVEL, cur + delta))
    if (next) {
      blk.dataset.level = String(next)
      blk.style.marginInlineStart = `${next * 24}px`
    } else {
      delete blk.dataset.level
      blk.style.marginInlineStart = ''
    }
  }
}

/**
 * Whether Tab types a tab character rather than moving the list level: with the caret inside a
 * paragraph it does, and at the start of one it does unless the paragraph is a list item
 * (`listBody`: a body placeholder, where every paragraph is one).
 */
export function tabTypesCharacter(
  root: HTMLElement,
  range: Range | null,
  listBody: boolean,
): boolean {
  if (!range?.collapsed) return false
  const at = range.startContainer
  const blk = Array.from(root.querySelectorAll<HTMLElement>('div')).find(
    (d) => !d.querySelector('div') && d.contains(at),
  )
  if (!blk) return false
  const head = document.createRange()
  head.setStart(blk, 0)
  head.setEnd(at, range.startOffset)
  if (head.toString() !== '') return true
  const bullet = blk.dataset.bullet ?? blk.dataset.hadBullet ?? 'none'
  return !(listBody || bullet !== 'none' || blk.dataset.level)
}
