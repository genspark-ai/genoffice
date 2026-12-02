import type { RenderNode } from '@genoffice/pptx-render'
import type { ElementTarget } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { isInkNode } from './ink'

type Picked = ElementTarget & { node: RenderNode }

/**
 * The objects a format pick reaches, each with its node: each selected object that
 * `accept`s, and for a selected group every member that does, through the groups inside it.
 */
export function selectionNodes(
  ctx: Pick<ActionCtx, 'selectedIds' | 'findNodeCtx'>,
  accept: (node: RenderNode) => boolean,
): Picked[] {
  const members = (node: RenderNode, groupId: string): Picked[] =>
    node.type === 'group'
      ? // a diagram's shapes are a picture of its items: there is no member to format
        node.smartArt
        ? []
        : node.children.flatMap((c) => members(c, groupId))
      : accept(node)
        ? [{ sourceId: node.sourceId, groupId, node }]
        : []
  return ctx.selectedIds.flatMap((id): Picked[] => {
    const found = ctx.findNodeCtx(id)
    if (!found) return []
    const { node, groupId } = found
    // a group picked inside the group being edited is addressed through that outer group
    if (node.type === 'group') return members(node, groupId ?? node.sourceId)
    return accept(node) ? [{ sourceId: id, ...(groupId ? { groupId } : {}), node }] : []
  })
}

export const selectionTargets = (
  ctx: Pick<ActionCtx, 'selectedIds' | 'findNodeCtx'>,
  accept: (node: RenderNode) => boolean,
): ElementTarget[] => selectionNodes(ctx, accept).map(({ node: _node, ...target }) => target)

/** A shape or text box that holds text */
export const hasTextBody = (node: RenderNode): boolean =>
  (node.type === 'text' || node.type === 'shape') && !!node.text

/** What Shape Effects and Picture Effects act on: shapes, text boxes and pictures */
export const takesEffects = (node: RenderNode): boolean =>
  node.type === 'shape' ||
  node.type === 'text' ||
  (node.type === 'picture' && !node.model3d && !node.ole && !isInkNode(node))

/** `selectionTargets` split the way setElementFont takes it */
export function fontTargets(
  ctx: Pick<ActionCtx, 'selectedIds' | 'findNodeCtx'> & Partial<Pick<ActionCtx, 'smartArtPick'>>,
): {
  sourceIds: string[]
  members?: Array<Required<ElementTarget>>
  smartArtNode?: number[]
} {
  const members = selectionTargets(
    { ...ctx, selectedIds: ctx.selectedIds.filter((id) => !ctx.findNodeCtx(id)?.groupId) },
    (n) => n.type === 'shape' || n.type === 'text',
  ).filter((t): t is Required<ElementTarget> => !!t.groupId)
  // a subgroup picked inside the group being edited: its members, named with the outer group
  const inner = selectionTargets(
    {
      ...ctx,
      selectedIds: ctx.selectedIds.filter((id) => {
        const f = ctx.findNodeCtx(id)
        return !!f?.groupId && f.node.type === 'group'
      }),
    },
    (n) => n.type === 'shape' || n.type === 'text',
  ) as Array<Required<ElementTarget>>
  members.push(...inner)
  if (!members.length) {
    // a pick on one item of the selected diagram is for that item
    const pick = ctx.smartArtPick
    const one = pick && ctx.selectedIds.length === 1 && ctx.selectedIds[0] === pick.sourceId
    return { sourceIds: ctx.selectedIds, ...(one ? { smartArtNode: pick.path } : {}) }
  }
  return {
    sourceIds: ctx.selectedIds.filter((id) => ctx.findNodeCtx(id)?.node.type !== 'group'),
    members,
  }
}
