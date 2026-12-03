/** Convert to SmartArt (Home > Paragraph): the text shape typed in or selected becomes a diagram in its place. */
import { REAL_DIAGRAM_LAYOUTS } from '../../../../packages/pptx-engine/src/smartart-layout'
import type { AddSmartArtOp } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { editCommitted, flushActiveEdit } from './active-edit'
import { t } from './i18n/locale'
import { CONVERT_SMARTART, SMARTART_GALLERY } from './insert-presets'

type Sel = Pick<ActionCtx, 'selectedIds' | 'findNodeCtx' | 'editing' | 'masterItems'>

/** The one top-level text shape the command takes; a shape being typed in counts before its text is committed */
export function convertSource(ctx: Sel): string | null {
  if (ctx.masterItems) return null
  const typing = ctx.editing
  if (typing?.groupId) return null
  const id = typing ? typing.sourceId : ctx.selectedIds.length === 1 ? ctx.selectedIds[0]! : null
  const found = id ? ctx.findNodeCtx(id) : null
  if (!id || !found || found.groupId) return null
  const node = found.node
  if ((node.type !== 'text' && node.type !== 'shape') || node.line || node.locked) return null
  return typing || node.text?.lines.some((l) => l.runs.some((r) => r.text.trim())) ? id : null
}

/** The layouts written as real diagrams (one object with its own parts) rather than shape groups */
export const isRealSmartArt = (layout: AddSmartArtOp['layout']): boolean =>
  layout in REAL_DIAGRAM_LAYOUTS

export const insertedStatusKey = (layout: AddSmartArtOp['layout']) =>
  isRealSmartArt(layout) ? 'appStatusDiagramInserted' : 'appStatusSmartArtInserted'

export const isSmartArtLayout = (v: unknown): v is AddSmartArtOp['layout'] =>
  SMARTART_GALLERY.some((def) => def.layout === v)

export function convertToSmartArt(getCtx: () => ActionCtx, layout: AddSmartArtOp['layout']): void {
  const before = getCtx()
  const sourceId = convertSource(before)
  if (!sourceId) return
  const slideIndex = before.current
  // the typed text is committed first; the editor is not reopened, its shape is gone
  void (async () => {
    await flushActiveEdit(before)
    await editCommitted(getCtx())
    const r = await window.slidesApi.convertToSmartArt({ slideIndex, sourceId, layout })
    if (!r) return
    const ctx = getCtx()
    ctx.setEditing(null)
    ctx.applySlide(slideIndex, r.slide)
    ctx.setSelectedIds([r.sourceId])
    const def = CONVERT_SMARTART.find((entry) => entry.layout === layout)
    const name = def
      ? t(def.key)
      : (SMARTART_GALLERY.find((entry) => entry.layout === layout)?.label ?? layout)
    ctx.setStatus(t(insertedStatusKey(layout), { name }))
  })()
}
