/**
 * Element/style actions extracted from App.tsx: fonts, paragraph
 * format, fill/stroke, background, theme, table style, and chart edits.
 * Functions read the latest App state through ActionCtx.
 */
import { targetCellRefs } from './table-actions'
import { fontTargets } from './selection-targets'
import { pickedSmartArtNode } from './smartart-design'
import type { RenderNode, ShapeRenderNode } from '@genoffice/pptx-render'
import { mergeSlideUpdate } from '../shared/slide-update'
import type {
  EditBackgroundOp,
  EditChartOp,
  EditStrokeOp,
  EditTableStyleOp,
  GradientFillSpec,
  SchemeFillSpec,
} from '../shared/ipc'
import type { ThemeColorPick } from '@genoffice/ui'
import type { FontSizeStep } from '@genoffice/pptx-ops/font-size'
import type { ActionCtx } from './action-context'
import { FIT_WIDTH } from './app-constants'
import {
  applySelectionFontFamily,
  applySelectionParagraphFormat,
  resizeSelectionFont,
  restoreEditSelection,
  setSelectionFontSizePt,
} from './TextEditOverlay'
import type { FormatCmd } from './components/Ribbon'
import type { SlideThemePreset } from './themes'
import type { ThemeScheme } from './theme-variants'
import { t } from './i18n/locale'

export function onFormat(cmd: FormatCmd): void {
  if (cmd === 'fontSizeUp') resizeSelectionFont(1)
  else if (cmd === 'fontSizeDown') resizeSelectionFont(-1)
  else document.execCommand(cmd)
}

// While editing, change the caret selection; with only an element selected, change it wholesale (applies to all the element's text runs)
export function onFontFamily(ctx: ActionCtx, family: string): void {
  if (ctx.editing || ctx.editingCell) {
    // The font combobox or its dropdown had focus: restore the saved text Range
    // before execCommand('fontName') so the highlighted text is the target
    // (genoffice#3520 item 10).
    restoreEditSelection()
    applySelectionFontFamily(family)
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      fontFamily: family,
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export function onFontSize(ctx: ActionCtx, pt: number): void {
  if (ctx.editing || ctx.editingCell) {
    restoreEditSelection()
    setSelectionFontSizePt(pt)
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      fontSizePt: pt,
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

// Grow/shrink relative to each run's own size, so a mixed-size shape keeps its contrast
export function onFontSizeStep(ctx: ActionCtx, step: FontSizeStep): void {
  if (ctx.editing || ctx.editingCell) {
    resizeSelectionFont(step.dir, step.mode)
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      fontSizeStep: step,
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

// While editing, change the caret's paragraph; with only an element selected, use the element-level paragraph format op (all paragraphs)
export function onAlign(ctx: ActionCtx, align: 'left' | 'center' | 'right' | 'justify'): void {
  if (ctx.editing || ctx.editingCell) {
    document.execCommand(
      align === 'left'
        ? 'justifyLeft'
        : align === 'center'
          ? 'justifyCenter'
          : align === 'right'
            ? 'justifyRight'
            : 'justifyFull',
    )
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementParagraphFormat({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      align,
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

// Toggling B/I/U/strikethrough on a selected element without editing: if all runs have it on, turn off, else turn all on
export function onTextToggle(
  ctx: ActionCtx,
  kind: 'bold' | 'italic' | 'underline' | 'strike',
): void {
  if (!ctx.selectedIds.length) return
  const cells = targetCellRefs(ctx)
  // a group answers with the text of its members, through the groups inside it
  const textsOf = (node: RenderNode | undefined): Array<ShapeRenderNode['text']> =>
    node?.type === 'group'
      ? node.children.flatMap(textsOf)
      : node?.type === 'table'
        ? node.cells
            .filter((c) => !cells || cells.some((x) => x.row === c.row && x.col === c.col))
            .map((c) => c.text)
        : node && (node.type === 'text' || node.type === 'shape')
          ? [(node as ShapeRenderNode).text]
          : []
  let allOn = true
  for (const id of ctx.selectedIds) {
    const node = ctx.findNodeCtx(id)?.node
    const runs = textsOf(node).flatMap(
      (text) =>
        text?.lines.flatMap((l) => l.runs).filter((r) => !r.isBullet && r.text.trim()) ?? [],
    )
    // a member without text does not hold the toggle on
    if (
      node?.type === 'group'
        ? runs.some((r) => !r[kind])
        : !runs.length || runs.some((r) => !r[kind])
    )
      allOn = false
  }
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      [kind]: !allOn,
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

// Change font color directly on a selected element (editing mode goes through execCommand on the selection)
export function onElementTextColor(ctx: ActionCtx, hex: string, theme?: ThemeColorPick): void {
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      ...(theme ? { colorScheme: theme } : { color: hex }),
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

/** Text Outline on the selected elements' text; null removes it */
export function onElementTextOutline(
  ctx: ActionCtx,
  outline: { color?: string; widthPt?: number } | null,
): Promise<void> {
  if (!ctx.selectedIds.length) return Promise.resolve()
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  return window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      outline: outline && {
        ...(outline.color ? { color: outline.color } : {}),
        ...(outline.widthPt != null ? { widthEmu: Math.round(outline.widthPt * 12700) } : {}),
      },
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => {
      if (r) ctx.applySlide(ctx.current, r)
    })
}

export interface ParagraphFormatPatch {
  bullet?: 'char' | 'number' | 'blip' | 'none'
  bulletChar?: string
  bulletFont?: string
  numType?: string
  startAt?: number
  bulletImage?: { base64: string; ext: string }
  bulletHangEmu?: number
  bulletSizePct?: number
  bulletColor?: string
  lineSpacingPct?: number
  lineSpacingPt?: number
  marLEmu?: number
  indentEmu?: number
  spaceBeforePt?: number
  spaceAfterPt?: number
  rtl?: boolean
  indentDelta?: 1 | -1
}

/** Patch keys the editing-mode selection path can express; anything else stays element-level */
const SELECTION_PATCH_KEYS = new Set([
  'bullet',
  'bulletChar',
  'bulletFont',
  'numType',
  'startAt',
  'bulletImage',
  'lineSpacingPct',
  'lineSpacingPt',
  'marLEmu',
  'indentEmu',
  'spaceBeforePt',
  'spaceAfterPt',
  'rtl',
])

// While editing, bullets/numbering/line spacing/paragraph spacing apply to the paragraphs covered
// by the caret/selection (PowerPoint semantics, committed with the edit); with an element selected
// they apply element-wide. Clicking the same bullet kind again = turn off (toggle semantics);
// editing mode judges by the paragraph div's marks, element mode by the render tree's bullet glyphs
export function onParagraphFormat(ctx: ActionCtx, patch: ParagraphFormatPatch): void {
  // Cell editing commits regenerate whole paragraphs from the overlay DOM, which round-trips
  // the rtl mark; the other selection keys keep their historical element-wide semantics there
  const selectable = ctx.editing
    ? Object.keys(patch).every((k) => SELECTION_PATCH_KEYS.has(k))
    : ctx.editingCell != null && Object.keys(patch).every((k) => k === 'rtl')
  if (selectable) {
    const active = document.activeElement
    if (!(active instanceof HTMLElement && active.isContentEditable)) restoreEditSelection()
    if (applySelectionParagraphFormat(patch)) return
  }
  if (!ctx.selectedIds.length) return
  // Picking an explicit glyph / scheme / picture always applies (no toggle-off)
  if (
    patch.bullet &&
    patch.bullet !== 'none' &&
    !patch.bulletChar &&
    !patch.numType &&
    !patch.bulletImage &&
    ctx.selectedIds.length === 1
  ) {
    const node = ctx.findNodeCtx(ctx.selectedIds[0]!)?.node
    const text =
      node && (node.type === 'text' || node.type === 'shape')
        ? (node as ShapeRenderNode).text
        : undefined
    const bulletRun = text?.lines.flatMap((l) => l.runs).find((r) => r.isBullet)
    const cur = bulletRun
      ? bulletRun.numType
        ? 'number'
        : bulletRun.image
          ? 'blip'
          : 'char'
      : null
    if (cur === patch.bullet) patch = { ...patch, bullet: 'none' }
  }
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  void window.slidesApi
    .setElementParagraphFormat({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      ...patch,
      ...(groupId ? { groupId } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export async function onFill(
  ctx: ActionCtx,
  sourceId: string,
  fill: string | GradientFillSpec | SchemeFillSpec,
  sameStep = false,
): Promise<boolean> {
  const groupId = ctx.groupIdOf(sourceId)
  const updated = await window.slidesApi.editFill({
    slideIndex: ctx.current,
    sourceId,
    fill,
    ...(groupId ? { groupId } : {}),
    ...pickedSmartArtNode(ctx, [sourceId]),
    ...(sameStep ? { sameStep } : {}),
  })
  if (updated) ctx.applySlide(ctx.current, updated)
  return !!updated
}

export async function onStroke(
  ctx: ActionCtx,
  sourceId: string,
  stroke: EditStrokeOp['stroke'],
  sameStep = false,
): Promise<boolean> {
  const groupId = ctx.groupIdOf(sourceId)
  const updated = await window.slidesApi.editStroke({
    slideIndex: ctx.current,
    sourceId,
    stroke,
    ...(groupId ? { groupId } : {}),
    ...pickedSmartArtNode(ctx, [sourceId]),
    ...(sameStep ? { sameStep } : {}),
  })
  if (updated) ctx.applySlide(ctx.current, updated)
  return !!updated
}

/** Omit that distributes over union members (plain Omit collapses the EditBackgroundOp union). */
type DistributiveOmit<T, K extends PropertyKey> = T extends unknown ? Omit<T, K> : never

export async function onBackground(
  ctx: ActionCtx,
  op: DistributiveOmit<EditBackgroundOp, 'fitWidthPx'>,
): Promise<void> {
  if (!ctx.slide) return
  const r = await window.slidesApi.editBackground({
    ...op,
    fitWidthPx: FIT_WIDTH,
  } as EditBackgroundOp)
  if (r) {
    ctx.setSlides((current) => mergeSlideUpdate(current, r))
    ctx.setDirty(true)
    ctx.setStatus(op.slideIndex === -1 ? t('appStatusBgAppliedAll') : '')
  }
}

// Apply theme: main process rewrites theme*.xml then reparses, sending back the whole RenderSlide set.
// All element ids change (save→reopen); selection/edit state is cleared too.
export async function applyThemePreset(ctx: ActionCtx, preset: SlideThemePreset): Promise<void> {
  if (!ctx.slide) return
  const r = await window.slidesApi.applyTheme({
    name: preset.name,
    colors: preset.colors,
    ...(preset.majorFont ? { majorFont: preset.majorFont } : {}),
    ...(preset.minorFont ? { minorFont: preset.minorFont } : {}),
    fitWidthPx: FIT_WIDTH,
  })
  if (r && !Array.isArray(r)) {
    ctx.setStatus(t('appStatusThemeApplyFailed', { error: r.error }))
    return
  }
  if (r) {
    ctx.setSlides(r)
    ctx.setSelectedIds([])
    ctx.setEditing(null)
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusThemeApplied', { name: preset.name }))
  }
}

/** Design > Variants: the theme's colour scheme alone, one undo step */
export async function applyThemeVariant(ctx: ActionCtx, scheme: ThemeScheme): Promise<boolean> {
  if (!ctx.slide) return false
  const r = await window.slidesApi.setThemeColors({
    name: scheme.name,
    colors: scheme.colors,
    fitWidthPx: FIT_WIDTH,
  })
  if (!r) return false
  ctx.setSlides(r)
  ctx.setSelectedIds([])
  ctx.setEditing(null)
  ctx.setDirty(true)
  ctx.setStatus(t('appStatusThemeApplied', { name: scheme.name }))
  return true
}

/** Replace Fonts: one font swapped for another across the deck; resolves to whether it changed */
export async function replaceFont(ctx: ActionCtx, from: string, to: string): Promise<boolean> {
  const r = await window.slidesApi.replaceFont({ from, to, fitWidthPx: FIT_WIDTH })
  if (!r) return false
  if (!Array.isArray(r)) {
    ctx.setStatus(r.error)
    return false
  }
  ctx.setSlides(r)
  ctx.setSelectedIds([])
  ctx.setEditing(null)
  ctx.setDirty(true)
  ctx.setStatus(t('ribbonReplaceFontDone', { from, to }))
  return true
}

/** Table style operations (delegated to IPC) */
export async function onEditTableStyle(
  ctx: ActionCtx,
  op: Omit<EditTableStyleOp, 'slideIndex' | 'sourceId'>,
): Promise<void> {
  if (!ctx.selectedNode || ctx.selectedNode.type !== 'table') return
  const oldId = ctx.selectedNode.sourceId
  const result = await window.slidesApi.editTableStyle({
    ...op,
    slideIndex: ctx.current,
    sourceId: oldId,
  })
  if (result) {
    ctx.applySlide(ctx.current, result.slide)
    // Element ids change after reparse: re-select so the "Table Design" tab doesn't jump away
    if (result.sourceId) {
      ctx.setSelectedIds([result.sourceId])
      if (ctx.editingCell?.sourceId === oldId)
        ctx.setEditingCell({ ...ctx.editingCell, sourceId: result.sourceId })
      if (ctx.tableRange?.sourceId === oldId)
        ctx.setTableRange({ ...ctx.tableRange, sourceId: result.sourceId })
    }
  }
}

/** Chart edit operations (delegated to IPC) */
export async function onEditChart(
  ctx: ActionCtx,
  op: Omit<EditChartOp, 'slideIndex' | 'sourceId'>,
): Promise<string | null> {
  if (!ctx.selectedNode || ctx.selectedNode.type !== 'chart') return null
  const groupId = ctx.groupIdOf(ctx.selectedNode.sourceId)
  const result = await window.slidesApi.editChart({
    ...op,
    slideIndex: ctx.current,
    sourceId: ctx.selectedNode.sourceId,
    ...(groupId ? { groupId } : {}),
  })
  if (!result) return null
  ctx.applySlide(ctx.current, result.slide)
  // Element ids change after reparse: re-select so the "Chart Design" tab doesn't jump away;
  // a chart in a group stays the selected member of it
  if (result.groupId) ctx.setEnteredGroupId(result.groupId)
  if (result.sourceId) ctx.setSelectedIds([result.sourceId])
  return result.sourceId
}

/** Open the chart data edit dialog */
export async function openChartDataDialog(ctx: ActionCtx): Promise<void> {
  if (!ctx.selectedNode || ctx.selectedNode.type !== 'chart') return
  const { sourceId } = ctx.selectedNode
  const data = await window.slidesApi.getChartData(ctx.current, sourceId, ctx.groupIdOf(sourceId))
  if (data) {
    ctx.setChartDataDialogInit(data)
    ctx.setChartDataDialogOpen(true)
  }
}
