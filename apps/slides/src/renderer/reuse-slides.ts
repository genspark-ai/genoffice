/** Insert > Slides From: pages taken from another presentation, or made from an outline file. */
import { FIT_WIDTH } from './app-constants'
import type { ActionCtx } from './action-context'
import type { PasteSlideResult, ReuseSource } from '../shared/ipc'
import { rangeSelection } from '../shared/slide-selection'
import { mergeSlideUpdate } from '../shared/slide-update'
import { t } from './i18n/locale'

// Reuse Slides runs one at a time, from the command to its file being loaded:
// with the pane open the command asks for a file again, as PowerPoint does
let reuseBusy = false
export function beginReuse(): boolean {
  if (reuseBusy) return false
  reuseBusy = true
  return true
}
export function endReuse(): void {
  reuseBusy = false
}

function showInserted(ctx: ActionCtx, r: PasteSlideResult): void {
  ctx.setSlides((slides) => mergeSlideUpdate(slides, r))
  ctx.setCurrent(r.index)
  ctx.setSelectedSlides(rangeSelection(r.index, r.index + Math.max(r.count - 1, 0)))
  ctx.setSelectedIds([])
  ctx.setEditing(null)
  ctx.setDirty(true)
  ctx.setStatus(t('appStatusSlidesInserted', { count: r.count }))
}

/**
 * The picker, then the source deck's pages; null when cancelled or unreadable.
 * `paneOpen`: the pane is showing an earlier file, which a failed pick leaves there.
 */
export async function pickReuseSource(
  ctx: ActionCtx,
  paneOpen = false,
): Promise<ReuseSource | null> {
  try {
    const source = await window.slidesApi.reusePick(FIT_WIDTH).catch(() => null)
    if (source && source.slides.length > 0) return source
    if (source) {
      ctx.setStatus(t('appStatusFileUnreadable'))
      if (!paneOpen) await window.slidesApi.reuseClose().catch(() => {})
    }
    return null
  } finally {
    endReuse()
  }
}

export async function insertReusedSlides(
  ctx: ActionCtx,
  slideIndexes: number[],
  keepSource: boolean,
): Promise<void> {
  const r = await window.slidesApi.reuseInsert({
    slideIndexes,
    afterIndex: ctx.current,
    fitWidthPx: FIT_WIDTH,
    keepSource,
  })
  if (r) showInserted(ctx, r)
  else ctx.setStatus(t('appStatusSlidePasteFailed'))
}

const OUTLINE_ERROR = {
  unreadable: 'appStatusFileUnreadable',
  empty: 'appStatusOutlineEmpty',
} as const

export async function importOutline(ctx: ActionCtx): Promise<void> {
  const r = await window.slidesApi.importOutline({ afterIndex: ctx.current, fitWidthPx: FIT_WIDTH })
  if (!r) return
  if ('error' in r) ctx.setStatus(t(OUTLINE_ERROR[r.error]))
  else showInserted(ctx, r)
}
