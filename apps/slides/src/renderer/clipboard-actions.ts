/**
 * Clipboard and format-painter actions extracted from App.tsx:
 * element copy/cut/paste/duplicate, slide copy/paste, external clipboard
 * ingestion, and the format painter. Functions take the ActionCtx built fresh per call.
 */
import type { ActionCtx } from './action-context'
import { flushActiveEdit } from './active-edit'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { PasteSlideMode, PasteSlideResult, PastedElements } from '../shared/ipc'
import { groupsMatrix, inFlippedGroup, memberSlideBox } from './group-members'
import { rangeSelection } from '../shared/slide-selection'
import { mergeSlideUpdate } from '../shared/slide-update'
import { FIT_WIDTH } from './app-constants'
import { renderSlidesToPngBase64 } from './export-render'
import { renderSelectionToPngBase64 } from './selection-image'
import {
  extractBrushFormat,
  computeBrushApply,
  buildEditParagraphsWithFormat,
} from './format-brush'
import { t } from './i18n/locale'
import { SLIDE_PASTE_MODE, type PasteFormat } from './paste-special'
import { restoreEditSelection } from './TextEditOverlay'

export async function deleteSelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length) {
    const groupId = ctx.enteredGroupId ? ctx.groupIdOf(ctx.selectedIds[0]!) : undefined
    const updated = await window.slidesApi.deleteElements({
      slideIndex: ctx.current,
      sourceIds: ctx.selectedIds,
      ...(groupId ? { groupId } : {}),
    })
    if (updated) ctx.applySlide(ctx.current, updated)
    if (groupId) ctx.setEnteredGroupId(null)
  }
  ctx.setSelectedIds([])
}

/** The top-level group these ids are members of, while it is the group being edited */
const memberGroupOf = (ctx: ActionCtx, ids: readonly string[]): { groupId?: string } => {
  const groupId = ctx.enteredGroupId && ids.length ? ctx.groupIdOf(ids[0]!) : undefined
  return groupId ? { groupId } : {}
}

/** The slide with the selected members standing on it as top-level nodes, for the picture of a copy */
function slideOfMembers(ctx: ActionCtx, slide: RenderSlide, ids: readonly string[]): RenderSlide {
  const nodes = ids.flatMap((id) => {
    const m = ctx.findNodeCtx(id)
    if (!m?.groups) return []
    // a mirrored group has no upright box for its members: the copy goes without a picture
    if (inFlippedGroup(m.groups)) throw new Error('member of a flipped group')
    return memberSlideBox(m.node, m.groups)
  })
  return { ...slide, nodes }
}

export async function copySelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length === 0) return
  const clipboardToken = crypto.randomUUID()
  const sourceIds = [...ctx.selectedIds]
  const member = memberGroupOf(ctx, sourceIds)
  const n = await window.slidesApi.copyElements({
    slideIndex: ctx.current,
    sourceIds,
    clipboardToken,
    ...member,
  })
  if (n > 0) {
    ctx.setHasClipboard(true)
    ctx.setStatus(t('appStatusCopied', { count: n }))
    if (ctx.slide) {
      try {
        const from = member.groupId ? slideOfMembers(ctx, ctx.slide, sourceIds) : ctx.slide
        const png = await renderSelectionToPngBase64(from, sourceIds, ctx.images)
        await window.slidesApi.copyElementsImage(clipboardToken, png)
      } catch {
        // The editable copy is already available if rendering or image decoding fails.
      }
    }
  }
}

export async function cutSelected(ctx: ActionCtx): Promise<void> {
  if (ctx.selectedIds.length === 0) return
  const n = await window.slidesApi.copyElements({
    slideIndex: ctx.current,
    sourceIds: ctx.selectedIds,
    cut: true,
    ...memberGroupOf(ctx, ctx.selectedIds),
  })
  if (n > 0) {
    ctx.setHasClipboard(true)
    await deleteSelected(ctx)
    ctx.setStatus(t('appStatusCut', { count: n }))
  }
}

/** Insert an external image at PowerPoint's dpi-aware size (main's pictureFrame), centered on the page or `atPx`. */
export async function insertExternalImage(
  ctx: ActionCtx,
  base64: string,
  ext: string,
  atPx?: { x: number; y: number },
): Promise<void> {
  const naturalPx = await new Promise<{ width: number; height: number }>((resolve) => {
    const img = new Image()
    img.onload = () => resolve({ width: img.naturalWidth || 320, height: img.naturalHeight || 240 })
    img.onerror = () => resolve({ width: 320, height: 240 })
    img.src = `data:image/${ext};base64,${base64}`
  })
  const r = await window.slidesApi.addImageBytes({
    slideIndex: ctx.current,
    base64,
    ext,
    naturalPx,
    ...(atPx ? { centerPx: atPx } : {}),
    fitWidthPx: FIT_WIDTH,
  })
  if (!r) return
  if ('error' in r) {
    ctx.setSelectedIds([])
    ctx.setStatus(t('appStatusImageUnsupported', { ext: r.ext.toUpperCase() }))
    return
  }
  ctx.applySlide(ctx.current, r.slide)
  ctx.setSelectedIds([r.sourceId])
}

export async function copySlides(ctx: ActionCtx, indexes: number[]): Promise<void> {
  const sel = [...new Set(indexes)].sort((a, b) => a - b).filter((i) => ctx.slides[i])
  if (!sel.length) return
  // Renderings ride along for 'picture'-mode pastes (the source deck may be
  // gone by paste time). Copy still succeeds if the capture fails.
  let pngs: string[] | undefined
  try {
    pngs = await renderSlidesToPngBase64(
      sel.map((i) => ctx.slides[i]!),
      ctx.images,
    )
  } catch {
    pngs = undefined
  }
  const ok = await window.slidesApi.copySlides({ slideIndexes: sel, ...(pngs ? { pngs } : {}) })
  ctx.setCanPasteSlide(ok)
  ctx.setStatus(ok ? t('appStatusSlideCopied') : t('appStatusSlideCopyFailed'))
}

function applySlidePaste(ctx: ActionCtx, r: PasteSlideResult, mode: PasteSlideMode): void {
  ctx.setSlides((slides) => mergeSlideUpdate(slides, r))
  ctx.setCurrent(r.index)
  ctx.setSelectedSlides(rangeSelection(r.index, r.index + Math.max(r.count - 1, 0)))
  ctx.setSelectedIds(r.sourceIds ?? [])
  ctx.setEditing(null)
  ctx.setDirty(true)
  ctx.setPasteFloater({ index: r.index, mode })
}

export async function pasteSlideAfter(
  ctx: ActionCtx,
  index: number,
  mode: PasteSlideMode = 'theme',
): Promise<void> {
  const r = await window.slidesApi.pasteSlide({ afterIndex: index, fitWidthPx: FIT_WIDTH, mode })
  if (!r) {
    ctx.setStatus(t('appStatusSlidePasteFailed'))
    return
  }
  applySlidePaste(ctx, r, mode)
}

/** Paste-options floater: redo the just-completed paste with another mode. */
export async function repasteSlideAs(ctx: ActionCtx, mode: PasteSlideMode): Promise<void> {
  if (ctx.pasteFloater?.mode === mode) return
  const r = await window.slidesApi.repasteSlide({ mode, fitWidthPx: FIT_WIDTH })
  if (!r) {
    ctx.setPasteFloater(null)
    ctx.setStatus(t('appStatusPasteOptionsExpired'))
    return
  }
  applySlidePaste(ctx, r, mode)
}

/**
 * Paste: whole slide (slide marker newest) → app elements (element marker not
 * overwritten externally) → external images → external text into a text box
 */
/**
 * OS clipboard text is attacker-influenced input: cap the expansion before
 * building the addElement op (a multi-MB paste would blow up IPC + engine).
 */
export const MAX_PASTE_TEXT_CHARS = 1_000_000
export const MAX_PASTE_PARAGRAPHS = 50_000

export function pasteParagraphs(text: string): {
  paragraphs: { runs: { text: string }[] }[]
  truncated: boolean
} {
  const lines = text.slice(0, MAX_PASTE_TEXT_CHARS).split(/\r?\n/)
  const kept = lines.slice(0, MAX_PASTE_PARAGRAPHS)
  return {
    paragraphs: kept.map((line) => ({ runs: [{ text: line }] })),
    truncated: text.length > MAX_PASTE_TEXT_CHARS || kept.length < lines.length,
  }
}

async function pasteTextBox(ctx: ActionCtx, text: string): Promise<void> {
  const w = 400
  const { paragraphs, truncated } = pasteParagraphs(text)
  const r = await window.slidesApi.addElement({
    slideIndex: ctx.current,
    kind: 'textbox',
    xPx: ((ctx.slide?.widthPx ?? FIT_WIDTH) - w) / 2,
    yPx: (ctx.slide?.heightPx ?? FIT_WIDTH * 0.5625) / 2 - 40,
    wPx: w,
    hPx: 80,
    fitWidthPx: FIT_WIDTH,
    paragraphs,
  })
  if (r) {
    ctx.applySlide(ctx.current, r.slide)
    ctx.setSelectedIds([r.sourceId])
    if (truncated) ctx.setStatus(t('appStatusPasteTruncated'))
  }
}

async function pasteCopiedElements(ctx: ActionCtx): Promise<void> {
  const r = await window.slidesApi.pasteElements({
    slideIndex: ctx.current,
    fitWidthPx: FIT_WIDTH,
  })
  if (r) {
    applyPasted(ctx, r)
    ctx.setEditing(null)
  }
}

/** The slide was reparsed: the group being edited is found again by its new id, or left */
function applyPasted(ctx: ActionCtx, r: PastedElements): void {
  ctx.applySlide(ctx.current, r.slide)
  if (ctx.enteredGroupId || r.groupId) ctx.setEnteredGroupId(r.groupId ?? null)
  ctx.setSelectedIds(r.sourceIds)
}

const pasteSlideHere = (ctx: ActionCtx, mode?: PasteSlideMode): Promise<void> =>
  pasteSlideAfter(ctx, Math.max(...ctx.selectedSlides, ctx.current), mode)

export async function pasteClipboard(ctx: ActionCtx): Promise<void> {
  const external = await window.slidesApi.clipboardExternal()
  if (external.kind === 'slide') return pasteSlideHere(ctx)
  if (external.kind === 'image') return insertExternalImage(ctx, external.base64, external.ext)
  if (external.kind === 'text') return pasteTextBox(ctx, external.text)
  await pasteCopiedElements(ctx)
}

/** Paste Special: the clipboard taken as the one format picked, through the same paths a plain paste uses */
export async function pasteAs(ctx: ActionCtx, format: PasteFormat): Promise<void> {
  const editing = !!(ctx.editing || ctx.editingCell)
  // what lands on the slide waits for the text edit left open under the dialog to commit
  if (editing && format !== 'html' && format !== 'text' && restoreEditSelection())
    await flushActiveEdit(ctx)
  const slideMode = SLIDE_PASTE_MODE[format]
  if (slideMode) return pasteSlideHere(ctx, slideMode)
  if (format === 'object') return pasteCopiedElements(ctx)
  if (format === 'picture') {
    const clip = await window.slidesApi.clipboardExternal('image')
    if (clip.kind === 'image') await insertExternalImage(ctx, clip.base64, clip.ext)
    return
  }
  if (editing) {
    // the dialog held the focus: the caret goes back first so the paste lands there
    if (restoreEditSelection())
      await window.slidesApi.nativeClipboard(format === 'html' ? 'paste' : 'pasteAndMatchStyle')
    return
  }
  const clip = await window.slidesApi.clipboardExternal('text')
  if (clip.kind === 'text') await pasteTextBox(ctx, clip.text)
}

/**
 * Duplicate in place (⌘D / Option+drag copy): doesn't touch the app clipboard, the copy becomes
 * selected. A member's copy joins its group. The step is on the slide; a drag inside a group
 * was measured along the axes of the groups above the dragged member and is turned to it.
 */
export async function duplicateSelected(
  ctx: ActionCtx,
  ids: string[],
  by: { dxPx: number; dyPx: number; dragged?: boolean } = { dxPx: 16, dyPx: 16 },
): Promise<void> {
  if (!ids.length) return
  const member = memberGroupOf(ctx, ids)
  const groups = member.groupId && by.dragged ? ctx.findNodeCtx(ids[0]!)?.groups : undefined
  const m = groupsMatrix(groups ?? [])
  const r = await window.slidesApi.duplicateElements({
    slideIndex: ctx.current,
    sourceIds: ids,
    dxPx: m[0] * by.dxPx + m[2] * by.dyPx,
    dyPx: m[1] * by.dxPx + m[3] * by.dyPx,
    fitWidthPx: FIT_WIDTH,
    ...member,
  })
  if (r) applyPasted(ctx, r)
}

// ── Format painter operations ───────────────────────────────────────────────

/** ⌘⇧C: copy the selected single element's format to the clipboard (without entering paste mode) */
export function copyFormat(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === ctx.selectedIds[0])
  if (!node) return
  const fmt = extractBrushFormat(node)
  if (fmt) {
    ctx.setBrushFormat(fmt)
    ctx.setStatus(t('appStatusFormatCopied'))
  }
}

/** ⌘⇧V: paste format onto selected elements (format must have been copied first) */
export async function pasteFormat(ctx: ActionCtx): Promise<void> {
  if (!ctx.brushFormat || ctx.selectedIds.length === 0 || !ctx.slide) return
  for (const id of ctx.selectedIds) {
    const node = ctx.slide.nodes.find((n) => n.sourceId === id)
    if (!node) continue
    const plan = computeBrushApply(ctx.brushFormat, node)
    // Apply fill
    if (plan.fillColor !== undefined) {
      await window.slidesApi.editFill({
        slideIndex: ctx.current,
        sourceId: id,
        fill: plan.fillColor,
      })
    }
    // Apply stroke
    if (plan.stroke !== undefined) {
      await window.slidesApi.editStroke({
        slideIndex: ctx.current,
        sourceId: id,
        stroke: plan.stroke,
      })
    }
    // Apply text format (runs + alignment)
    if ((plan.runFormat || plan.align) && (node.type === 'shape' || node.type === 'text')) {
      const paras = buildEditParagraphsWithFormat(node, plan.runFormat, plan.align)
      if (paras) {
        const updated = await window.slidesApi.editText({
          slideIndex: ctx.current,
          sourceId: id,
          paragraphs: paras,
        })
        if (updated) ctx.applySlide(ctx.current, updated)
      }
    } else if (plan.fillColor !== undefined || plan.stroke !== undefined) {
      // fill/stroke were applied; re-render to get the latest page
      const updated = await window.slidesApi.editFill({
        slideIndex: ctx.current,
        sourceId: id,
        fill: plan.fillColor ?? 'none',
      })
      if (updated) ctx.applySlide(ctx.current, updated)
    }
  }
  // Fetch the latest page again
  // (each operation above already called applySlide; pull once more at the end to be sure it's fresh)
  ctx.setStatus(t('appStatusFormatPasted'))
}

/** Format painter button single click: copy current format + enter single-paste mode */
export function onFormatBrushClick(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === ctx.selectedIds[0])
  if (!node) return
  const fmt = extractBrushFormat(node)
  if (!fmt) return
  ctx.setBrushFormat(fmt)
  ctx.setBrushMode('once')
  ctx.setStatus(t('appStatusBrushOnce'))
}

/** Format painter button double click: enter continuous mode */
export function onFormatBrushDoubleClick(ctx: ActionCtx): void {
  if (ctx.selectedIds.length !== 1 || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === ctx.selectedIds[0])
  if (!node) return
  const fmt = extractBrushFormat(node)
  if (!fmt) return
  ctx.setBrushFormat(fmt)
  ctx.setBrushMode('continuous')
  ctx.setStatus(t('appStatusBrushContinuous'))
}

/** Apply format when an element is clicked in format painter mode */
export async function applyBrushToElement(ctx: ActionCtx, targetId: string): Promise<void> {
  if (!ctx.brushFormat || !ctx.slide) return
  const node = ctx.slide.nodes.find((n) => n.sourceId === targetId)
  if (!node) return
  const plan = computeBrushApply(ctx.brushFormat, node)

  if (plan.fillColor !== undefined) {
    const updated = await window.slidesApi.editFill({
      slideIndex: ctx.current,
      sourceId: targetId,
      fill: plan.fillColor,
    })
    if (updated) ctx.applySlide(ctx.current, updated)
  }
  if (plan.stroke !== undefined) {
    const updated = await window.slidesApi.editStroke({
      slideIndex: ctx.current,
      sourceId: targetId,
      stroke: plan.stroke,
    })
    if (updated) ctx.applySlide(ctx.current, updated)
  }
  if ((plan.runFormat || plan.align) && (node.type === 'shape' || node.type === 'text')) {
    const paras = buildEditParagraphsWithFormat(node, plan.runFormat, plan.align)
    if (paras) {
      const updated = await window.slidesApi.editText({
        slideIndex: ctx.current,
        sourceId: targetId,
        paragraphs: paras,
      })
      if (updated) ctx.applySlide(ctx.current, updated)
    }
  }

  if (ctx.brushMode === 'once') {
    ctx.setBrushMode(null)
    ctx.setStatus(t('appStatusFormatApplied'))
  }
}
