/**
 * Global keyboard shortcuts extracted from App.tsx: ⌘Z undo, ⌘F
 * find, zoom, element clipboard, format painter, selection cycling, nudging…
 * The handler reads the latest App state through ActionCtx, so App attaches it
 * once with an empty dependency list.
 */
import { isCommandKey } from '@genoffice/ui/command-key'
import { nextTabStop, tabStops } from './tab-walk'
import { cellAt, stepRange, type RangeStep } from './table-range'
import { deleteSelectedVertex } from './edit-points-actions'
import { moveBack, type Matrix } from './crop-frame'
import { groupsMatrix, inFlippedGroup, memberSlideBox } from './group-members'
import type { FontSizeStep } from '@genoffice/pptx-ops/font-size'
import type { ActionCtx, EditingState } from './action-context'
import type { EditTransformMultiOp } from '../shared/ipc'
import { FIT_WIDTH } from './app-constants'
import { arrowMove, scaleAboutCenter, type KeyBox } from './arrow-keys'
import { isConnectorNode, isEditableText } from './konva-adapter'
import * as clipboardActions from './clipboard-actions'
import * as arrangeActions from './arrange-actions'
import * as slideActions from './slide-actions'
import * as showActions from './show-actions'
import * as styleActions from './style-actions'
import { canSmartArtAction, diagramOf, smartArtNodeAction } from './smartart-design'
import * as tableActions from './table-actions'
import { deleteAnimations, selectedAnimRows } from './animation-actions'
import { flushActiveEdit } from './file-actions'
import { inSmartArtItem, isTypingHeld } from './active-edit'
import { shouldRouteHistoryToDeck } from './undo-routing'
import { rangeSelection } from '../shared/slide-selection'
import { nextPreset, prevPreset } from './zoom-steps'
import { isModalOpen, openFindPanel } from './modal-open'

/** Whether focus is in a text input (input/textarea/contentEditable) — these cases use native undo/delete */
export function inTextField(): boolean {
  const el = document.activeElement as HTMLElement | null
  return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable)
}

/** The text edit overlay (shape text or table cell) is the one contentEditable the format shortcuts act in */
export function inEditorOverlay(): boolean {
  return !!document.activeElement?.closest('.slide-text-editor')
}

/** Text of the slide is being typed: shape text, a table cell or a SmartArt item */
export function typingSlideText(ctx: ActionCtx): boolean {
  return (!!(ctx.editing || ctx.editingCell) && inEditorOverlay()) || inSmartArtItem()
}

const ALIGN_KEYS: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
  l: 'left',
  e: 'center',
  r: 'right',
  j: 'justify',
}

const TOGGLE_KEYS: Record<string, 'bold' | 'italic' | 'underline'> = {
  b: 'bold',
  i: 'italic',
  u: 'underline',
}

/** ⌘]/⌘[ = ±1 pt; ⇧⌘> / ⇧⌘< = next/previous ladder rung (key is layout-resolved, so '.'/',' cover keyboards where Shift yields no '>'/'<') */
function fontSizeStepFor(e: KeyboardEvent): FontSizeStep | null {
  if (!e.shiftKey) {
    if (e.key === ']') return { dir: 1, mode: 'point' }
    if (e.key === '[') return { dir: -1, mode: 'point' }
    return null
  }
  if (e.key === '>' || e.key === '.') return { dir: 1, mode: 'ladder' }
  if (e.key === '<' || e.key === ',') return { dir: -1, mode: 'ladder' }
  return null
}

/** Letter of a modifier chord by physical key, so Ctrl+C still means copy
 *  under an Arabic (or other non-Latin) keyboard layout where e.key is 'ؤ'.
 *  AltGraph is excluded: AltGr letter combos must never become chords. */
function shortcutKey(e: KeyboardEvent): string {
  if (e.getModifierState?.('AltGraph')) return e.key.toLowerCase()
  const code = e.code
  if (typeof code === 'string' && /^Key[A-Z]$/.test(code)) return code.slice(3).toLowerCase()
  return e.key.toLowerCase()
}

/** PowerPoint deletes/cuts/copies whole slides only while the thumbnail pane, outline pane or sorter has keyboard focus */
export function slideRailHasFocus(): boolean {
  return !!document.activeElement?.closest('.slide-list, .outline-pane, .sorter-view')
}

const ARROW_STEPS: Record<string, RangeStep | undefined> = {
  ArrowLeft: 'left',
  ArrowRight: 'right',
  ArrowUp: 'up',
  ArrowDown: 'down',
}

/**
 * How a key pressed on a lone selected text shape opens the edit session (PowerPoint):
 * a printable character replaces the whole text, Enter selects all of it, F2 leaves the
 * caret after it. IME start key is 'Process' with length>1 and naturally excluded.
 */
function editEntry(e: KeyboardEvent, ctx: ActionCtx): Partial<EditingState> | null {
  if (e.metaKey || e.ctrlKey || e.altKey) return null
  if (e.key.length === 1) return { replaceWith: e.key }
  if (e.key !== 'Enter' && e.key !== 'F2') return null
  if (e.shiftKey || e.defaultPrevented || ctx.masterItems || ctx.viewMode === 'reading') return null
  return e.key === 'Enter' ? { selectAll: true } : {}
}

// Shortcuts: ⌘/Ctrl+Z undo, ⇧⌘Z / Ctrl+Y redo, ⌘/Ctrl+=/-/0 zoom,
// Delete/Backspace delete selection, arrow keys nudge selection
export function handleGlobalKeydown(
  ctx: ActionCtx,
  e: KeyboardEvent,
  platform = navigator.platform,
): void {
  if (ctx.slideShow || ctx.presenter) return // In show/presenter view: navigation keys are handled by those views
  const mac = /mac/i.test(platform)
  // ⌘ on the Mac, Ctrl elsewhere: Control stays with the Mac's text keys (⌃E end of line…)
  const mod = isCommandKey(e, mac)
  const inField = inTextField()
  const { editing, selectedIds, slide } = ctx
  // Under a modal dialog no key reaches the deck, and a field keeps its own.
  // Elsewhere in the dialog the browser's ⌘A would select the whole page.
  if (isModalOpen()) {
    const key = shortcutKey(e)
    if (mod && !e.altKey && (key === 'f' || (key === 'a' && !inField))) e.preventDefault()
    return
  }
  // F5 show from start / ⇧F5 from current slide
  if (e.key === 'F5' && !mod) {
    e.preventDefault()
    showActions.startSlideShow(ctx, !e.shiftKey)
    return
  }
  // PowerPoint for macOS: ⌘+Enter starts from the current slide. Keep
  // Ctrl+Enter untouched on Windows, where PowerPoint uses it to move between
  // placeholders (and Shift+F5 already starts from the current slide).
  if (
    /mac/i.test(platform) &&
    e.metaKey &&
    !e.ctrlKey &&
    !e.altKey &&
    !e.shiftKey &&
    e.key === 'Enter'
  ) {
    // from the text being typed the show starts too, once that text is committed
    const typing = typingSlideText(ctx)
    if (ctx.cropTarget || (!typing && (e.defaultPrevented || editing || inField))) return
    e.preventDefault()
    showActions.startSlideShow(ctx, false)
    return
  }
  // PowerPoint's new-slide chord: Ctrl+M on Windows, ⇧⌘N on mac. The renderer sees ⌘M
  // before the menu accelerator (measured), so it must stay untouched there for Minimize.
  // Commits an open text edit and the notes draft first, in save()'s order.
  if (
    mod &&
    !e.altKey &&
    ((!mac && !e.shiftKey && shortcutKey(e) === 'm') ||
      (mac && e.metaKey && e.shiftKey && shortcutKey(e) === 'n'))
  ) {
    if (e.defaultPrevented || ctx.viewMode === 'reading' || ctx.masterItems || ctx.cropTarget)
      return
    e.preventDefault()
    void flushActiveEdit(ctx)
      .then(() => ctx.flushNotes())
      .then(() => slideActions.addSlide(ctx))
    return
  }
  // Undo/redo (menu accelerators normally intercept; fallback for shell/menuless scenarios)
  const inText =
    isTypingHeld() || (!!ctx.editing && !!document.activeElement?.closest('.slide-text-editor'))
  if (mod && !e.altKey && shortcutKey(e) === 'z') {
    if (inText) {
      e.preventDefault()
      void (e.shiftKey ? ctx.redo() : ctx.undo())
      return
    }
    if (editing || (inField && !shouldRouteHistoryToDeck(e.target as HTMLElement))) return
    e.preventDefault()
    void (e.shiftKey ? ctx.redo() : ctx.undo())
    return
  }
  if (mod && !e.altKey && shortcutKey(e) === 'y') {
    if (inText) {
      e.preventDefault()
      void ctx.redo()
      return
    }
    if (editing || (inField && !shouldRouteHistoryToDeck(e.target as HTMLElement))) return
    e.preventDefault()
    void ctx.redo()
    return
  }
  // ⌘F find/replace
  // ⇧⌘F is the menu bar's Bring to Front on macOS
  if (mod && !e.altKey && !(mac && e.shiftKey) && shortcutKey(e) === 'f') {
    if (editing) return
    e.preventDefault()
    openFindPanel(ctx.setFindOpen)
    return
  }
  // ⌘K: annotate the selection with an AI edit
  if (mod && !e.altKey && !e.shiftKey && shortcutKey(e) === 'k') {
    if (editing || inField || selectedIds.length === 0) return
    e.preventDefault()
    ctx.openAskPopover()
    return
  }
  // ⌘P print
  if (mod && !e.altKey && !e.shiftKey && shortcutKey(e) === 'p') {
    if (editing || inField) return
    e.preventDefault()
    ctx.setPrintDlgOpen(true)
    return
  }
  // PowerPoint text formatting: ⌘L/E/R/J align, ⌘]/⌘[ ±1 pt, ⇧⌘>/⇧⌘< grow/shrink
  // font, ⌘B/I/U. Inside the edit overlay they hit the selection (B/I/U stay
  // native there); with shapes selected they change the whole shapes; any other
  // field keeps its native keys.
  if (
    mod &&
    !e.altKey &&
    !e.defaultPrevented &&
    !ctx.masterItems &&
    ctx.viewMode !== 'reading' &&
    !ctx.cropTarget
  ) {
    const inEditor = !!(editing || ctx.editingCell) && inEditorOverlay()
    if (inEditor || (!inField && selectedIds.length > 0)) {
      const lower = e.key.toLowerCase()
      const align = e.shiftKey ? undefined : ALIGN_KEYS[lower]
      if (align) {
        e.preventDefault()
        styleActions.onAlign(ctx, align)
        return
      }
      const step = fontSizeStepFor(e)
      if (step) {
        e.preventDefault()
        styleActions.onFontSizeStep(ctx, step)
        return
      }
      const toggle = e.shiftKey ? undefined : TOGGLE_KEYS[lower]
      if (toggle && !inEditor) {
        e.preventDefault()
        styleActions.onTextToggle(ctx, toggle)
        return
      }
    }
  }
  // Zoom shortcut fallback
  if (mod && !inField && (e.key === '=' || e.key === '+')) {
    e.preventDefault()
    ctx.setZoom(nextPreset)
    return
  }
  if (mod && !inField && e.key === '-') {
    e.preventDefault()
    ctx.setZoom(prevPreset)
    return
  }
  if (mod && !inField && e.key === '0') {
    e.preventDefault()
    ctx.setZoom(1)
    return
  }
  if (editing || inField) return
  // ⌘C/⌘X with text dragged in plain DOM (e.g. AI panel, focus on body): let the
  // native copy run instead of hijacking it for the slide/element clipboard
  if (mod && !e.altKey && !e.shiftKey && ['c', 'C', 'x', 'X'].includes(e.key)) {
    const sel = window.getSelection()
    if (sel && !sel.isCollapsed) return
  }
  // An open overlay (menu, dialog, popover, crop, media, draw mode) owns Escape outright
  if (e.key === 'Escape' && ctx.overlayOpen) return
  // Esc: drop the ink pen/highlighter/eraser back to the select tool (PowerPoint behavior)
  if (e.key === 'Escape' && ctx.inkTool !== 'select') {
    e.preventDefault()
    ctx.setInkTool('select')
    return
  }
  // Esc: exit format painter continuous mode
  if (e.key === 'Escape' && ctx.brushMode) {
    e.preventDefault()
    ctx.setBrushMode(null)
    ctx.setStatus('')
    return
  }
  if (e.key === 'Escape' && ctx.animPainter) {
    e.preventDefault()
    ctx.setAnimPainter(null)
    ctx.setStatus('')
    return
  }
  if (e.key === 'Escape' && ctx.editPointsTarget) {
    e.preventDefault()
    ctx.setEditPointsTarget(null)
    return
  }
  // Edit Points: Delete removes the selected vertex, not the shape
  if ((e.key === 'Delete' || e.key === 'Backspace') && ctx.editPointsTarget?.vertex != null) {
    e.preventDefault()
    deleteSelectedVertex(ctx)
    return
  }
  // Element clipboard (text editing uses the native clipboard, not intercepted).
  // ⌃⌘V is the menu's Paste Special, not a paste.
  if (mod && !e.altKey && !(e.metaKey && e.ctrlKey) && shortcutKey(e) === 'v') {
    if (e.shiftKey) {
      // ⌘⇧V: paste format
      e.preventDefault()
      void clipboardActions.pasteFormat(ctx)
      return
    }
    e.preventDefault()
    void clipboardActions.pasteClipboard(ctx)
    return
  }
  // Cells picked in a table: arrows and Tab move the pick, Shift+arrow extends it, Enter or
  // F2 opens the cell, a typed character opens it and replaces its text, Esc drops the pick
  // and leaves the table selected, Delete empties the cells. A ribbon control with the focus keeps the keys it navigates and acts with
  const range = ctx.tableRange
  const tbl = range && slide?.nodes.find((n) => n.sourceId === range.sourceId)
  const onCanvas = document.activeElement === document.body
  if (range && tbl?.type === 'table' && !mod && !e.altKey && !inField) {
    const step = ARROW_STEPS[e.key]
    if (step && onCanvas) {
      e.preventDefault()
      ctx.setTableRange(stepRange(tbl.cells, range, step, e.shiftKey))
      return
    }
    if (e.key === 'Tab' && onCanvas) {
      e.preventDefault()
      void tableActions.tabPick(ctx, e.shiftKey ? -1 : 1)
      return
    }
    // an Enter already used, as by the dialog it confirmed, opens nothing
    if ((e.key === 'Enter' || e.key === 'F2') && onCanvas && !e.defaultPrevented) {
      e.preventDefault()
      ctx.setEditing(null)
      ctx.setEditingCell({ sourceId: range.sourceId, ...range.focus })
      return
    }
    if (e.key.length === 1 && onCanvas && !ctx.masterItems && ctx.viewMode !== 'reading') {
      e.preventDefault()
      const cell = cellAt(tbl.cells, range.anchor) ?? range.anchor
      ctx.setEditing(null)
      ctx.setEditingCell({
        sourceId: range.sourceId,
        row: cell.row,
        col: cell.col,
        replaceWith: e.key,
      })
      return
    }
    if (e.key === 'Escape') {
      e.preventDefault()
      ctx.setTableRange(null)
      return
    }
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault()
      void tableActions.clearTarget(ctx)
      return
    }
  }
  // Esc steps out of a pick inside a chart: the point, then its series, then the chart
  if (e.key === 'Escape' && ctx.chartPick) {
    e.preventDefault()
    const { sourceId, row, pt } = ctx.chartPick
    ctx.setChartPick(pt == null ? null : { sourceId, row })
    return
  }
  // Esc leaves the item picked inside a diagram and keeps the diagram selected
  if (e.key === 'Escape' && ctx.smartArtPick) {
    e.preventDefault()
    ctx.setSmartArtPick(null)
    return
  }
  // Esc deselects (PowerPoint), from a member of a group as well: not back to the group
  if (e.key === 'Escape' && (selectedIds.length > 0 || ctx.enteredGroupId)) {
    e.preventDefault()
    ctx.setSelectedIds([])
    if (ctx.enteredGroupId) ctx.setEnteredGroupId(null)
    return
  }
  // Typing / Enter / F2 directly on a selected text shape enters editing
  if (selectedIds.length === 1 && document.activeElement === document.body) {
    const entry = editEntry(e, ctx)
    const ctx0 = entry && ctx.findNodeCtx(selectedIds[0]!)
    const n0 = ctx0?.node
    // the text overlay cannot follow a flipped group
    const upright = !ctx0?.groups || !inFlippedGroup(ctx0.groups)
    if (entry && n0 && isEditableText(n0) && upright) {
      e.preventDefault()
      ctx.setEditing({
        sourceId: n0.sourceId,
        ...entry,
        ...(ctx0.groupId ? { groupId: ctx0.groupId } : {}),
      })
      return
    }
  }
  // Tab / Shift+Tab: walk the objects in z-order, a group's members after the group. Only take over when
  // focus is on the canvas/body, not hijacking focus navigation in ribbon controls etc.
  if (e.key === 'Tab' && !mod && !e.altKey && document.activeElement === document.body) {
    const last = selectedIds[selectedIds.length - 1]
    const current = last
      ? {
          id: last,
          ...(ctx.enteredGroupId && ctx.groupIdOf(last) ? { groupId: ctx.enteredGroupId } : {}),
        }
      : null
    const next = nextTabStop(tabStops(slide?.nodes ?? []), current, e.shiftKey ? -1 : 1)
    if (next) {
      e.preventDefault()
      // a member is selected inside its group; anything else is selected from outside one
      if ((next.groupId ?? null) !== ctx.enteredGroupId) ctx.setEnteredGroupId(next.groupId ?? null)
      ctx.setSelectedIds([next.id])
    }
    return
  }
  // ⌘A: every slide with the rail/sorter focused (PowerPoint), otherwise every
  // element on the page (excluding decoration layer/placeholder chips/full-page backgrounds)
  if (mod && !e.altKey && shortcutKey(e) === 'a') {
    e.preventDefault()
    if (slideRailHasFocus() && ctx.slides.length > 0) {
      ctx.setSelectedSlides(rangeSelection(0, ctx.slides.length - 1))
      return
    }
    const ids = (slide?.nodes ?? [])
      .filter((n) => !n.decoration && !n.background && n.type !== 'placeholder-chip')
      .map((n) => n.sourceId)
    if (ids.length) ctx.setSelectedIds(ids)
    return
  }
  // Nothing selected: ↑/↓ and PageUp/PageDown switch slides from either the
  // canvas (body focus) or the thumbnail rail (PowerPoint behavior; mac
  // keyboards have no physical PageUp/PageDown). defaultPrevented skips events
  // already consumed by the reading view's capture-phase handler; the focus
  // check keeps ribbon widgets untouched.
  if (selectedIds.length === 0) {
    const railFocus = slideRailHasFocus()
    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.slides.length > 0 &&
      (railFocus || document.activeElement === document.body) &&
      (e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'PageUp' || e.key === 'PageDown')
    ) {
      e.preventDefault()
      const delta = e.key === 'ArrowUp' || e.key === 'PageUp' ? -1 : 1
      const next = Math.max(0, Math.min(ctx.current + delta, ctx.slides.length - 1))
      ctx.setCurrent(next)
      ctx.setSelectedSlides([next])
      return
    }
    // PowerPoint: with no shape selected Delete takes the effects selected in the Animation Pane
    const animRows = ctx.animSelectionShown ? selectedAnimRows(ctx) : []
    if (
      !railFocus &&
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      !ctx.overlayOpen &&
      ctx.inkTool === 'select' &&
      ctx.viewMode !== 'reading' &&
      (window.getSelection()?.isCollapsed ?? true) &&
      animRows.length &&
      (e.key === 'Delete' || e.key === 'Backspace')
    ) {
      e.preventDefault()
      deleteAnimations(ctx, animRows)
      return
    }
    // Slide-level Delete/Backspace/⌘C/⌘X/Home/End only with the rail or sorter focused:
    // deselecting on the canvas and pressing Delete must not drop the slide.
    if (!railFocus) return
    // Home/End jump to the first/last slide; with Shift the range grows from the anchor (PowerPoint)
    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.slides.length > 0 &&
      (e.key === 'Home' || e.key === 'End')
    ) {
      e.preventDefault()
      const edge = e.key === 'Home' ? 0 : ctx.slides.length - 1
      if (e.shiftKey) {
        ctx.setSelectedSlides(rangeSelection(ctx.current, edge))
      } else {
        ctx.setCurrent(edge)
        ctx.setSelectedSlides([edge])
      }
      return
    }
    // Delete/Backspace removes the selected slides (same action as the thumbnail
    // context menu; deleteSlides keeps ≥1 slide). Not while inking or in
    // reading view (both clear the selection), and not with plain-DOM text
    // dragged (AI panel): the key targets that text.
    if (
      !mod &&
      !e.altKey &&
      !e.defaultPrevented &&
      !ctx.masterItems &&
      ctx.inkTool === 'select' &&
      ctx.viewMode !== 'reading' &&
      ctx.slides.length > 0 &&
      (window.getSelection()?.isCollapsed ?? true) &&
      (e.key === 'Delete' || e.key === 'Backspace')
    ) {
      e.preventDefault()
      void slideActions.deleteSlides(ctx, ctx.selectedSlides)
      return
    }
    if (mod && !e.altKey && !e.shiftKey && shortcutKey(e) === 'c') {
      e.preventDefault()
      void clipboardActions.copySlides(ctx, ctx.selectedSlides)
    } else if (mod && !e.altKey && !e.shiftKey && shortcutKey(e) === 'x') {
      e.preventDefault()
      void slideActions.cutSlides(ctx, ctx.selectedSlides)
    }
    return
  }
  if (mod && !e.altKey && shortcutKey(e) === 'c') {
    if (e.shiftKey) {
      // ⌘⇧C: copy format
      e.preventDefault()
      clipboardActions.copyFormat(ctx)
      return
    }
    e.preventDefault()
    void clipboardActions.copySelected(ctx)
    return
  }
  if (mod && !e.altKey && shortcutKey(e) === 'x') {
    e.preventDefault()
    void clipboardActions.cutSelected(ctx)
    return
  }
  // ⌘D duplicate in place
  // ⇧⌘D is the menu bar's Duplicate Slide on macOS
  if (mod && !e.altKey && !(mac && e.shiftKey) && shortcutKey(e) === 'd') {
    e.preventDefault()
    void clipboardActions.duplicateSelected(ctx, selectedIds)
    return
  }
  // ⌘G group / ⌘⇧G ungroup
  if (mod && !e.altKey && shortcutKey(e) === 'g') {
    e.preventDefault()
    if (e.shiftKey) void arrangeActions.ungroupSelected(ctx)
    else void arrangeActions.groupSelected(ctx)
    return
  }
  if (e.key === 'Delete' || e.key === 'Backspace') {
    e.preventDefault()
    // an item picked inside a diagram goes alone; the last one goes with its diagram
    if (canSmartArtAction(diagramOf(ctx.selectedNode), ctx.smartArtPick, 'delete'))
      void smartArtNodeAction(ctx, 'delete')
    else void clipboardActions.deleteSelected(ctx)
    return
  }
  // Option/Alt+Left/Right turns the selection 15 degrees, with Control one degree (PowerPoint)
  if (e.altKey) {
    const side = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0
    const turn = side * (e.ctrlKey ? 1 : 15)
    if (!turn || e.metaKey || e.shiftKey || ctx.masterItems || ctx.viewMode === 'reading') return
    e.preventDefault()
    const turned: EditTransformMultiOp['items'] = []
    for (const id of selectedIds) {
      const nodeCtx = ctx.findNodeCtx(id)
      // connectors and tables have no rotation handle either
      if (!nodeCtx || isConnectorNode(nodeCtx.node) || nodeCtx.node.type === 'table') continue
      const b = nodeCtx.node.box
      turned.push({
        sourceId: id,
        xPx: b.x,
        yPx: b.y,
        wPx: b.w,
        hPx: b.h,
        rotationDeg: ((((b.rotationDeg ?? 0) + turn) % 360) + 360) % 360,
        ...(nodeCtx.groupId ? { groupId: nodeCtx.groupId } : {}),
      })
    }
    void commitTransforms(ctx, turned)
    return
  }
  let ux = 0
  let uy = 0
  if (e.key === 'ArrowLeft') ux = -1
  else if (e.key === 'ArrowRight') ux = 1
  else if (e.key === 'ArrowUp') uy = -1
  else if (e.key === 'ArrowDown') uy = 1
  else return
  e.preventDefault()
  // PowerPoint tiers: an arrow moves to the next grid line while Snap to Grid is on and one
  // screen pixel while it is off, ⌘ (Mac) / Ctrl always one pixel — on the Mac ⌃+arrows belong to
  // Mission Control; Shift changes the width (Left /
  // Right) or the height (Up / Down) about the centre, both for an object with Lock aspect
  // ratio on, as a picture has from the start.
  // A multi-selection commits as one undo step.
  const scale = e.shiftKey && !mod
  const moved: Array<{
    id: string
    groupId?: string
    via?: Matrix
    box: KeyBox & { rotationDeg: number }
    /** the box as it stands on the slide: a member's own box is in its group's px */
    onSlide: KeyBox
  }> = []
  for (const id of selectedIds) {
    const nodeCtx = ctx.findNodeCtx(id)
    if (!nodeCtx || nodeCtx.node.locked) continue
    if (scale && isConnectorNode(nodeCtx.node)) continue
    const b = nodeCtx.node.box
    const box = { x: b.x, y: b.y, w: b.w, h: b.h, rotationDeg: b.rotationDeg }
    moved.push({
      id,
      ...(nodeCtx.groupId ? { groupId: nodeCtx.groupId } : {}),
      ...(nodeCtx.groups ? { via: groupsMatrix(nodeCtx.groups) } : {}),
      onSlide: nodeCtx.groups ? memberSlideBox(nodeCtx.node, nodeCtx.groups).box : box,
      box: scale
        ? scaleAboutCenter(
            box,
            ux > 0 || uy < 0,
            nodeCtx.node.aspectLocked ? 'both' : ux ? 'w' : 'h',
          )
        : box,
    })
  }
  if (!scale && moved.length) {
    // the selection moves as one: its leading edge is the one that finds the grid line
    const lo = Math.min(...moved.map((m) => (ux ? m.onSlide.x : m.onSlide.y)))
    const hi = Math.max(
      ...moved.map((m) => (ux ? m.onSlide.x + m.onSlide.w : m.onSlide.y + m.onSlide.h)),
    )
    const by = arrowMove(
      lo,
      hi,
      ux + uy > 0 ? 1 : -1,
      mod ? null : ctx.gridStepPx,
      1 / (ctx.zoom || 1),
    )
    for (const m of moved) {
      // a member moves along the slide's axes, whatever way its groups are turned
      const [dx, dy] = m.via
        ? moveBack(m.via, ux ? by : 0, uy ? by : 0)
        : [ux ? by : 0, uy ? by : 0]
      m.box.x += dx
      m.box.y += dy
    }
  }
  const items: EditTransformMultiOp['items'] = moved.map((m) => ({
    sourceId: m.id,
    xPx: m.box.x,
    yPx: m.box.y,
    wPx: m.box.w,
    hPx: m.box.h,
    rotationDeg: m.box.rotationDeg,
    ...(m.groupId ? { groupId: m.groupId } : {}),
  }))
  void commitTransforms(ctx, items)
}

/** One element keeps the per-element transform path; several go out as a single batch. */
async function commitTransforms(
  ctx: ActionCtx,
  items: EditTransformMultiOp['items'],
): Promise<void> {
  if (!items.length) return
  if (items.length === 1) {
    const it = items[0]!
    await ctx.onTransform(
      it.sourceId,
      { x: it.xPx, y: it.yPx, w: it.wPx, h: it.hPx, rotationDeg: it.rotationDeg },
      undefined,
      it.groupId,
    )
    return
  }
  const updated = await window.slidesApi.editTransformMulti({
    slideIndex: ctx.current,
    fitWidthPx: FIT_WIDTH,
    items,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}
