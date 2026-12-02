/** Text Effects, Merge Shapes and Reroute Connectors: what the selection offers and the requests they send. */
import type { RenderNode, ShapeRenderNode } from '@genoffice/pptx-render'
import type { ElementTarget, MergeShapesMode, TextEffectsPatch } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { isConnectorNode } from './konva-adapter'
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

/** The ids Merge Shapes takes, first selected first; null unless two or more top-level shapes with an outline are selected */
export function mergeTargets(ctx: Sel): string[] | null {
  if (ctx.selectedIds.length < 2) return null
  const ok = ctx.selectedIds.every((id) => {
    const found = ctx.findNodeCtx(id)
    return !!found && !found.groupId && isShape(found.node) && !found.node.line
  })
  return ok ? ctx.selectedIds : null
}

export async function mergeShapes(ctx: ActionCtx, mode: MergeShapesMode): Promise<void> {
  const ids = mergeTargets(ctx)
  if (!ids) return
  const slideIndex = ctx.current
  const r = await window.slidesApi.mergeShapes({ slideIndex, ids, mode })
  if (!r) return
  ctx.applySlide(slideIndex, r)
  ctx.setSelectedIds([ids[0]!])
}

export function rerouteTargets(ctx: Sel): string[] {
  return ctx.selectedIds.filter((id) => {
    const found = ctx.findNodeCtx(id)
    return !!found && !found.groupId && isConnectorNode(found.node)
  })
}

export async function rerouteConnectors(ctx: ActionCtx): Promise<void> {
  const ids = rerouteTargets(ctx)
  if (!ids.length) return
  const slideIndex = ctx.current
  const r = await window.slidesApi.rerouteConnectors({ slideIndex, ids })
  if (r) ctx.applySlide(slideIndex, r)
}
