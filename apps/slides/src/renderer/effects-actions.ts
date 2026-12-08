/** Text Effects, Merge Shapes and Reroute Connectors: what the selection offers and the requests they send. */
import type { RenderNode, ShapeRenderNode } from '@genoffice/pptx-render'
import type { ElementTarget, MergeShapesMode, TextEffectsPatch } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { isInkNode } from './ink'
import { selectionTargets } from './selection-targets'

type Sel = Pick<ActionCtx, 'selectedIds' | 'findNodeCtx'>

const isShape = (n: RenderNode): n is ShapeRenderNode => n.type === 'shape' || n.type === 'text'

/** Shapes and text boxes that hold text, through selected groups */
export const textEffectTargets = (ctx: Sel): ElementTarget[] =>
  selectionTargets(ctx, (n) => isShape(n) && !n.line && !!n.text?.lines.some((l) => l.runs.length))

export function applyTextEffects(
  ctx: ActionCtx,
  effects: TextEffectsPatch,
  targets = textEffectTargets(ctx),
): Promise<void> {
  if (!targets.length) return Promise.resolve()
  const slideIndex = ctx.current
  return window.slidesApi.setTextEffects({ slideIndex, targets, effects }).then((r) => {
    if (r) ctx.applySlide(slideIndex, r)
  })
}

const mergeable = (n: RenderNode): boolean =>
  isShape(n) ? !n.line : n.type === 'picture' && !n.media && !n.model3d && !n.ole && !isInkNode(n)

/**
 * What Merge Shapes takes, first selected first: two or more top-level shapes or pictures
 * with an outline. Null for any other selection; a member of a group is never merged.
 */
export function mergeTargets(ctx: Sel): { ids: string[] } | null {
  if (ctx.selectedIds.length < 2) return null
  const ok = ctx.selectedIds.every((id) => {
    const f = ctx.findNodeCtx(id)
    return !!f && !f.groupId && mergeable(f.node)
  })
  return ok ? { ids: ctx.selectedIds } : null
}

export async function mergeShapes(ctx: ActionCtx, mode: MergeShapesMode): Promise<void> {
  const targets = mergeTargets(ctx)
  if (!targets) return
  const slideIndex = ctx.current
  const r = await window.slidesApi.mergeShapes({ slideIndex, ...targets, mode })
  if (!r) return
  ctx.applySlide(slideIndex, r)
  ctx.setSelectedIds([targets.ids[0]!])
}

/** The selected connectors that are joined to a shape at either end */
export function rerouteTargets(ctx: Sel): ElementTarget[] {
  return ctx.selectedIds.flatMap((id): ElementTarget[] => {
    const found = ctx.findNodeCtx(id)
    if (!found || !isShape(found.node) || !found.node.line?.connected) return []
    return [{ sourceId: id, ...(found.groupId ? { groupId: found.groupId } : {}) }]
  })
}

export async function rerouteConnectors(ctx: ActionCtx): Promise<void> {
  const targets = rerouteTargets(ctx)
  if (!targets.length) return
  const slideIndex = ctx.current
  const r = await window.slidesApi.rerouteConnectors({ slideIndex, targets })
  if (r) ctx.applySlide(slideIndex, r)
}
