/**
 * A member of a top-level group, at any depth: found by its id, with the groups from the
 * top-level one down to the one it sits in. A member's box is in the px of that last group.
 */
import type { GroupRenderNode, PictureRenderNode, RenderNode } from '@genoffice/pptx-render'
import { groupMatrix, multiply, turnMatrix, type Matrix } from './crop-frame'

export interface Member {
  node: RenderNode
  /** from the top-level group down to the group the member sits in */
  groups: GroupRenderNode[]
}

/** A group whose members can be picked: a diagram's shapes are a picture of its items */
export const isEnterable = (n: RenderNode | null | undefined): n is GroupRenderNode =>
  n?.type === 'group' && !n.smartArt

/**
 * Whether something inside the group, at any depth, is one of `wanted`. A diagram counts
 * with the groups here: an effect can be on one of its shapes.
 */
export function hasMemberWhere(g: GroupRenderNode, wanted: (n: RenderNode) => boolean): boolean {
  return g.children.some((c) => wanted(c) || (c.type === 'group' && hasMemberWhere(c, wanted)))
}

export function findMember(top: GroupRenderNode, id: string): Member | null {
  for (const c of top.children) {
    if (c.sourceId === id) return { node: c, groups: [top] }
    const below = isEnterable(c) ? findMember(c, id) : null
    if (below) return { node: below.node, groups: [top, ...below.groups] }
  }
  return null
}

/** The element pick a node is drawn with: its own, or the one of a chart somewhere inside it */
export const pickFor = <P extends { sourceId: string }>(
  n: RenderNode,
  pick: P | null | undefined,
): P | null =>
  pick && (pick.sourceId === n.sourceId || (isEnterable(n) && !!findMember(n, pick.sourceId)))
    ? pick
    : null

/** Every member that is not itself a group, through the groups inside this one, back to front */
export function leafMembers(group: GroupRenderNode): RenderNode[] {
  return group.children.flatMap((c) => (isEnterable(c) ? leafMembers(c) : [c]))
}

/** Child indexes from the group down to the member; null when it is not in the group */
export function memberPlace(top: GroupRenderNode, id: string): number[] | null {
  for (let i = 0; i < top.children.length; i++) {
    const c = top.children[i]!
    if (c.sourceId === id) return [i]
    const below = c.type === 'group' ? memberPlace(c, id) : null
    if (below) return [i, ...below]
  }
  return null
}

export function memberAtPlace(top: RenderNode | undefined, place: number[]): RenderNode | null {
  let at = top
  for (const i of place) at = at?.type === 'group' ? at.children[i] : undefined
  return at ?? null
}

/** The px a member's box is in, to the slide */
export function groupsMatrix(groups: readonly GroupRenderNode[]): Matrix {
  return groups.reduce<Matrix>((m, g) => multiply(m, groupMatrix(g.box)), [1, 0, 0, 1, 0, 0])
}

const apply = (m: Matrix, x: number, y: number): [number, number] => [
  m[0] * x + m[2] * y + m[4],
  m[1] * x + m[3] * y + m[5],
]

function invert(m: Matrix): Matrix | null {
  const det = m[0] * m[3] - m[1] * m[2]
  if (Math.abs(det) < 1e-12) return null
  const [a, b, c, d] = [m[3] / det, -m[1] / det, -m[2] / det, m[0] / det]
  return [a, b, c, d, -(a * m[4] + c * m[5]), -(b * m[4] + d * m[5])]
}

/**
 * The frontmost member under a point given in the group's own px: a shape or picture,
 * never a group on the way down to it (PowerPoint picks the object, not the group it is in).
 */
export function memberAt(group: GroupRenderNode, x: number, y: number): RenderNode | null {
  for (let i = group.children.length - 1; i >= 0; i--) {
    const c = group.children[i]!
    const back = invert(turnMatrix(c.box))
    const [px, py] = back ? apply(back, x, y) : [x, y]
    const { box } = c
    if (px < box.x || px > box.x + box.w || py < box.y || py > box.y + box.h) continue
    if (!isEnterable(c)) return c
    const below = memberAt(c, px - box.x, py - box.y)
    if (below) return below
  }
  return null
}

/** The corners of a member's box on the slide, through its own turn and its groups' */
export function memberCorners(member: Member): Array<[number, number]> {
  const m = multiply(groupsMatrix(member.groups), turnMatrix(member.node.box))
  const { x, y, w, h } = member.node.box
  return [apply(m, x, y), apply(m, x + w, y), apply(m, x + w, y + h), apply(m, x, y + h)]
}

/** Whether a group above the member is flipped: text typed there cannot be shown upright in place */
export const inFlippedGroup = (groups: readonly GroupRenderNode[]): boolean =>
  groups.some((g) => !!g.box.flipH || !!g.box.flipV)

/**
 * A member's box as it stands on the slide when no group above it is flipped: its centre
 * carried through the groups, turned by its own angle and theirs.
 */
export function memberSlideBox<N extends RenderNode>(
  node: N,
  groups: readonly GroupRenderNode[],
): N {
  const { box } = node
  const [cx, cy] = apply(groupsMatrix(groups), box.x + box.w / 2, box.y + box.h / 2)
  const turn = groups.reduce((deg, g) => deg + g.box.rotationDeg, box.rotationDeg)
  return {
    ...node,
    box: { ...box, x: cx - box.w / 2, y: cy - box.h / 2, rotationDeg: ((turn % 360) + 360) % 360 },
  }
}

/**
 * A member as a top-level node that draws the same picture: its centre carried through
 * the groups, and their turns and flips folded into its own. Its members, when it is a
 * group, stay in its px.
 */
export function memberOnSlide<N extends RenderNode>(
  node: N,
  groups: readonly GroupRenderNode[],
): N {
  if (!groups.length) return node
  const { box } = node
  const m = multiply(groupsMatrix(groups), turnMatrix(box))
  const [cx, cy] = apply(m, box.x + box.w / 2, box.y + box.h / 2)
  const flipH = groups.reduce((f, g) => f !== !!g.box.flipH, !!box.flipH)
  const flipV = groups.reduce((f, g) => f !== !!g.box.flipV, !!box.flipV)
  // with the flips taken out, what is left of the matrix is a turn
  const sx = flipH ? -1 : 1
  const deg = (Math.atan2(m[1] * sx, m[0] * sx) * 180) / Math.PI
  return {
    ...node,
    box: {
      ...box,
      x: cx - box.w / 2,
      y: cy - box.h / 2,
      centerX: cx,
      centerY: cy,
      rotationDeg: ((deg % 360) + 360) % 360,
      flipH,
      flipV,
    },
  }
}

/** An object of the slide by its id: a top-level node, or a member of a group at any depth. */
export function findOnSlide(nodes: readonly RenderNode[], id: string): Member | null {
  for (const n of nodes) {
    if (n.decoration) continue
    if (n.sourceId === id) return { node: n, groups: [] }
    const below = isEnterable(n) ? findMember(n, id) : null
    if (below) return below
  }
  return null
}

/**
 * Every video and audio of the slide as a top-level node, back to front: one inside a
 * group stands where its groups carry it, with their turns and flips.
 */
export function mediaOnSlide(
  nodes: readonly RenderNode[],
  groups: readonly GroupRenderNode[] = [],
): PictureRenderNode[] {
  return nodes.flatMap((n) => {
    if (n.type === 'picture') return n.media ? [memberOnSlide(n, groups)] : []
    return isEnterable(n) && !n.decoration ? mediaOnSlide(n.children, [...groups, n]) : []
  })
}

const GROUPABLE = new Set(['text', 'shape', 'picture', 'chart'])

/** What Arrange > Group takes, as PowerPoint does: shapes, pictures, charts and embedded objects; not tables */
export const groupableNode = (n: RenderNode): boolean =>
  !n.noGroup && (GROUPABLE.has(n.type) || (n.type === 'placeholder-chip' && n.kind === 'ole'))

/** Two or more unlocked top-level objects that Group takes */
export const canGroupSelection = (ctx: {
  slide: { nodes: RenderNode[] } | null | undefined
  selectedIds: readonly string[]
}): boolean =>
  ctx.selectedIds.length >= 2 &&
  ctx.selectedIds.every((id) => {
    const n = ctx.slide?.nodes.find((nn) => nn.sourceId === id)
    // a locked object stays out of groups, as its lock says
    return !!n && !n.locked && groupableNode(n)
  })
