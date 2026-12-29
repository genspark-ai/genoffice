/**
 * Element arrangement actions extracted from App.tsx: grouping,
 * ungrouping, align/distribute, z-order, and freehand ink. Functions read the
 * latest App state through ActionCtx.
 */
import type { GroupRenderNode, RenderNode, RenderSlide } from '@genoffice/pptx-render'
import type { EditGroupMemberOp, ReorderDirection } from '../shared/ipc'
import type { ActionCtx, UngroupedSet } from './action-context'
import { FIT_WIDTH } from './app-constants'
import { canGroupSelection, groupableNode, memberAtPlace, memberPlace } from './group-members'
import {
  inkmlStroke,
  inkNodesOf,
  inkSourceIds,
  rasterizeStroke,
  type InkPoint,
  type InkStroke,
} from './ink'
import {
  ERASER_RADIUS,
  erasePart,
  eraseSegment,
  lassoHits,
  pageStroke,
  type EraserKind,
} from './ink-erase'
import { t } from './i18n/locale'
import type { AlignTarget } from './commands/arrange-menu'

export async function groupSelected(ctx: ActionCtx): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide || !canGroupSelection(ctx)) return
  const result = await window.slidesApi.groupElements({
    slideIndex: current,
    sourceIds: selectedIds,
  })
  if (result) {
    ctx.applySlide(current, result.slide)
    ctx.setSelectedIds([result.groupId])
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusGrouped'))
  }
}

export async function ungroupSelected(ctx: ActionCtx): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide || selectedIds.length !== 1) return
  const id = selectedIds[0]!
  const node = slide.nodes.find((n) => n.sourceId === id)
  if (!node || node.type !== 'group' || node.locked || node.smartArt) return
  const groupNode = node as GroupRenderNode
  const childIds = groupNode.children.map((c) => c.sourceId)
  const updated = await window.slidesApi.ungroupElement({
    slideIndex: current,
    sourceId: id,
  })
  if (updated) {
    ctx.applySlide(current, updated)
    const newIds = childIds.filter((cid) => updated.nodes.some((n) => n.sourceId === cid))
    ctx.setSelectedIds(newIds.length > 0 ? newIds : [])
    const slidePath = updated.partPath
    if (slidePath && newIds.length >= 2) {
      ctx.setUngroupedSets((sets) => [
        ...sets.filter(
          (s) => s.slidePath !== slidePath || !s.sourceIds.some((id) => newIds.includes(id)),
        ),
        { slidePath, sourceIds: newIds },
      ])
    }
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusUngrouped'))
  }
}

/**
 * Former members of the remembered group any selected id belongs to, restricted to
 * those still on the slide as groupable top-level elements (PowerPoint regroups
 * every survivor, not just the selection).
 */
export function regroupCandidates(
  sets: UngroupedSet[],
  slide: Pick<RenderSlide, 'partPath' | 'nodes'>,
  selectedIds: string[],
): string[] | null {
  if (!slide.partPath) return null
  const set = sets.find(
    (s) => s.slidePath === slide.partPath && s.sourceIds.some((id) => selectedIds.includes(id)),
  )
  if (!set) return null
  const memberIds = set.sourceIds.filter((id) => {
    const n = slide.nodes.find((nn) => nn.sourceId === id)
    return n && groupableNode(n)
  })
  return memberIds.length >= 2 ? memberIds : null
}

export async function regroupSelected(ctx: ActionCtx): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide) return
  const memberIds = regroupCandidates(ctx.ungroupedSets, slide, selectedIds)
  if (!memberIds) return
  const result = await window.slidesApi.groupElements({
    slideIndex: current,
    sourceIds: memberIds,
  })
  if (result) {
    ctx.applySlide(current, result.slide)
    ctx.setSelectedIds([result.groupId])
    // The set stays: inside the group it yields no candidates, and undo of this regroup
    // brings the members (and Regroup) straight back
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusGrouped'))
  }
}

export type AlignOp =
  'left' | 'center-h' | 'right' | 'top' | 'center-v' | 'bottom' | 'distribute-h' | 'distribute-v'

interface Rect {
  x: number
  y: number
  w: number
  h: number
}

function boundsOf(rects: readonly Rect[]): Rect {
  const x = Math.min(...rects.map((r) => r.x))
  const y = Math.min(...rects.map((r) => r.y))
  return {
    x,
    y,
    w: Math.max(...rects.map((r) => r.x + r.w)) - x,
    h: Math.max(...rects.map((r) => r.y + r.h)) - y,
  }
}

/**
 * Where an align or distribute puts each rect, or null when it has nothing to do.
 * Aligning to the selection uses the rects' own bounds and spreads the middle
 * ones between the two outermost (three or more); aligning to the slide uses
 * the slide and spaces the rects evenly between its edges.
 */
export function alignedPositions(
  rects: readonly Rect[],
  op: AlignOp,
  alignTo: AlignTarget,
  slide: { w: number; h: number },
): Array<{ x: number; y: number }> | null {
  if (rects.length === 0) return null
  const toSlide = alignTo === 'slide'
  const container = toSlide ? { x: 0, y: 0, w: slide.w, h: slide.h } : boundsOf(rects)
  if (op === 'distribute-h' || op === 'distribute-v') {
    if (!toSlide && rects.length < 3) return null
    const horizontal = op === 'distribute-h'
    const lo = (r: Rect) => (horizontal ? r.x : r.y)
    const len = (r: Rect) => (horizontal ? r.w : r.h)
    const order = rects.map((r, i) => ({ r, i })).sort((a, b) => lo(a.r) - lo(b.r))
    const span = horizontal ? container.w : container.h
    const total = order.reduce((sum, { r }) => sum + len(r), 0)
    const gap = (span - total) / (toSlide ? rects.length + 1 : rects.length - 1)
    const out = rects.map((r) => ({ x: r.x, y: r.y }))
    let cursor = (horizontal ? container.x : container.y) + (toSlide ? gap : 0)
    for (const { r, i } of order) {
      out[i] = horizontal ? { x: cursor, y: r.y } : { x: r.x, y: cursor }
      cursor += len(r) + gap
    }
    return out
  }
  return rects.map((r) => {
    let { x, y } = r
    if (op === 'left') x = container.x
    else if (op === 'center-h') x = container.x + (container.w - r.w) / 2
    else if (op === 'right') x = container.x + container.w - r.w
    else if (op === 'top') y = container.y
    else if (op === 'center-v') y = container.y + (container.h - r.h) / 2
    else if (op === 'bottom') y = container.y + container.h - r.h
    return { x, y }
  })
}

/**
 * Align or distribute the selection, relative to the slide or to itself as
 * the Align to Slide / Align Selected Objects pick says. A locked object keeps
 * its place and still counts as part of the selection it is aligned with.
 */
export async function alignSelected(ctx: ActionCtx, op: AlignOp): Promise<void> {
  const { slide, selectedIds, current } = ctx
  if (!slide || selectedIds.length === 0) return
  const nodes = selectedIds
    .map((id) => slide.nodes.find((n) => n.sourceId === id))
    .filter(Boolean) as RenderNode[]
  const positions = alignedPositions(
    nodes.map((n) => ({ x: n.box.x, y: n.box.y, w: n.box.w, h: n.box.h })),
    op,
    ctx.alignTo,
    { w: slide.widthPx, h: slide.heightPx },
  )
  if (!positions) return
  const items = nodes
    .map((n, i) => ({
      sourceId: n.sourceId,
      xPx: positions[i]!.x,
      yPx: positions[i]!.y,
      wPx: n.box.w,
      hPx: n.box.h,
      rotationDeg: n.box.rotationDeg,
    }))
    .filter((_, i) => !nodes[i]!.locked)
  if (items.length === 0) return

  const updated = await window.slidesApi.batchEditTransform({
    slideIndex: current,
    fitWidthPx: FIT_WIDTH,
    items,
  })
  if (updated) {
    ctx.applySlide(current, updated)
    ctx.setDirty(true)
  }
}

/** Top-level objects that overlap the given one, itself included */
export function overlappingIds(slide: Pick<RenderSlide, 'nodes'>, sourceId: string): string[] {
  const nodes = slide.nodes.filter((n) => !n.decoration)
  const target = nodes.find((n) => n.sourceId === sourceId)
  const a = target?.box
  if (!target || !a) return []
  return nodes
    .filter((n) => {
      const b = n.box
      if (!b) return false
      return (
        n === target || (a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h)
      )
    })
    .map((n) => n.sourceId)
}

/** Reorder Objects needs two objects to put in a different order */
export const canReorderObjects = (ctx: Pick<ActionCtx, 'slide'>): boolean =>
  (ctx.slide?.nodes ?? []).filter((n) => !n.decoration).length >= 2

/** Reorder Overlapping Objects needs one picked object with something over or under it */
export const canReorderOverlapping = (ctx: Pick<ActionCtx, 'slide' | 'selectedIds'>): boolean =>
  !!ctx.slide &&
  ctx.selectedIds.length === 1 &&
  overlappingIds(ctx.slide, ctx.selectedIds[0]!).length >= 2

/**
 * The objects the lock commands act on: the picked top-level objects, or the one being
 * typed in; inside a group, its picked members.
 */
export function lockTargets(ctx: ActionCtx): RenderNode[] {
  if (ctx.enteredGroupId) {
    return ctx.selectedIds.flatMap((id) => {
      const found = ctx.findNodeCtx(id)
      return found?.groupId === ctx.enteredGroupId ? [found.node] : []
    })
  }
  const ids =
    ctx.selectedIds.length > 0
      ? ctx.selectedIds
      : ctx.editing && !ctx.editing.groupId
        ? [ctx.editing.sourceId]
        : []
  const nodes = ctx.slide?.nodes ?? []
  return ids.flatMap((id) => nodes.find((n) => n.sourceId === id && !n.decoration) ?? [])
}

/**
 * Lock or unlock top-level objects, or with `aspect` their aspect ratio. Locking reparses the slide and renews its
 * element ids, so the selection is carried over by position.
 */
export async function setObjectsLocked(
  ctx: ActionCtx,
  sourceIds: string[],
  locked: boolean,
  aspect = false,
): Promise<Map<string, string>> {
  const { slide, current } = ctx
  const renewed = new Map<string, string>()
  if (!slide || sourceIds.length === 0) return renewed
  const places = ctx.selectedIds.map((id) => slide.nodes.findIndex((n) => n.sourceId === id))
  const updated = await window.slidesApi.setObjectsLocked({
    slideIndex: current,
    sourceIds,
    locked,
    ...(aspect ? { aspect } : {}),
  })
  if (!updated) return renewed
  ctx.applySlide(current, updated)
  const kept = updated.nodes.length === slide.nodes.length
  ctx.setSelectedIds(
    kept ? places.flatMap((at) => (at >= 0 ? [updated.nodes[at]!.sourceId] : [])) : [],
  )
  ctx.setDirty(true)
  if (kept) slide.nodes.forEach((n, i) => renewed.set(n.sourceId, updated.nodes[i]!.sourceId))
  return renewed
}

/**
 * Rename, hide, lock or move members of a top-level group. The slide is re-read and its
 * ids renewed: the group stays entered or selected, and what was picked is found by place.
 */
export async function editGroupMembers(
  ctx: ActionCtx,
  groupId: string,
  members: string[],
  edit: EditGroupMemberOp['edit'],
): Promise<void> {
  const { slide, current } = ctx
  if (!slide || members.length === 0) return
  const groupOf = (nodes: RenderNode[], id: string): GroupRenderNode | null => {
    const group = nodes.find((n) => n.sourceId === id)
    return group?.type === 'group' ? group : null
  }
  const count = (g: GroupRenderNode | null): number =>
    g ? g.children.reduce((n, c) => n + 1 + (c.type === 'group' ? count(c) : 0), 0) : 0
  const entered = ctx.enteredGroupId === groupId
  const before = entered ? groupOf(slide.nodes, groupId) : null
  const places = ctx.selectedIds.map((id) =>
    before ? memberPlace(before, id) : [slide.nodes.findIndex((n) => n.sourceId === id)],
  )
  const r = await window.slidesApi.editGroupMember({ slideIndex: current, groupId, members, edit })
  if (!r) return
  ctx.applySlide(current, r.slide)
  const after = entered ? groupOf(r.slide.nodes, r.groupId) : null
  // a member hidden or moved changes the places: nothing stays picked then
  const kept =
    (entered ? count(after) === count(before) : r.slide.nodes.length === slide.nodes.length) &&
    !('to' in edit)
  if (entered) ctx.setEnteredGroupId(r.groupId)
  ctx.setSelectedIds(
    kept
      ? places.flatMap((place) => {
          if (!place || place[0]! < 0) return []
          const node = entered ? memberAtPlace(after!, place) : r.slide.nodes[place[0]!]
          return node ? [node.sourceId] : []
        })
      : [],
  )
  ctx.setDirty(true)
}

/** Lock when anything picked is still unlocked, otherwise unlock; `way` says which outright */
export async function toggleLock(ctx: ActionCtx, way?: boolean): Promise<void> {
  const targets = lockTargets(ctx)
  if (targets.length === 0) return
  const lock = way ?? targets.some((n) => !n.locked)
  if (ctx.enteredGroupId) {
    await editGroupMembers(
      ctx,
      ctx.enteredGroupId,
      targets.filter((n) => !!n.locked !== lock).map((n) => n.sourceId),
      { locked: lock },
    )
    return
  }
  await setObjectsLocked(
    ctx,
    targets.map((n) => n.sourceId),
    lock,
  )
}

export async function reorderSelected(
  ctx: ActionCtx,
  sourceId: string,
  dir: ReorderDirection,
): Promise<void> {
  const updated = await window.slidesApi.reorderElement({
    slideIndex: ctx.current,
    sourceId,
    dir,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}

// ── Draw (freehand ink): one stroke = one transparent PNG picture element ────

export async function commitInk(ctx: ActionCtx, stroke: InkStroke): Promise<void> {
  if (!ctx.slide) return
  const raster = rasterizeStroke(stroke)
  const r = await window.slidesApi.addInk({
    slideIndex: ctx.current,
    base64: raster.base64,
    xPx: raster.xPx,
    yPx: raster.yPx,
    wPx: raster.wPx,
    hPx: raster.hPx,
    fitWidthPx: FIT_WIDTH,
    payload: raster.payload,
  })
  if (r) ctx.applySlide(ctx.current, r.slide)
}

/**
 * Mirror the selection across its own axis. Unlike align/distribute this is
 * not renderer geometry: flipH/flipV are a:xfrm attributes, so the main process toggles
 * them on the model.
 */
export async function flipSelected(ctx: ActionCtx, axis: 'h' | 'v'): Promise<void> {
  const sourceIds = ctx.selectedIds.filter((id) => !ctx.findNodeCtx(id)?.node.locked)
  if (sourceIds.length === 0) return
  const groupId = ctx.groupIdOf(sourceIds[0]!)
  const updated = await window.slidesApi.flipElements({
    slideIndex: ctx.current,
    sourceIds,
    axis,
    ...(groupId ? { groupId } : {}),
  })
  if (updated) {
    ctx.applySlide(ctx.current, updated)
    ctx.setDirty(true)
  }
}

/**
 * Rotate each selected element by ±90° around its own visual center (PowerPoint
 * context-menu semantics), through the same transform-commit path as the rotate handle.
 * The model/render convention pivots rotation on the box origin (flip-adjusted corner),
 * so keeping the center fixed means moving the origin to its new orbit position — the
 * same compensation the Konva Transformer bakes into x/y during a handle rotation.
 * Connectors are skipped — their geometry is endpoint-based (no Transformer either).
 */
export async function rotateSelected(ctx: ActionCtx, deltaDeg: number): Promise<void> {
  const items: Array<{
    sourceId: string
    box: { x: number; y: number; w: number; h: number; rotationDeg: number }
    groupId?: string
  }> = []
  for (const id of ctx.selectedIds) {
    const found = ctx.findNodeCtx(id)
    if (!found || found.node.locked) continue
    const { node, groupId } = found
    const isConnector =
      (node.type === 'shape' || node.type === 'text') && !!(node as { line?: unknown }).line
    if (isConnector) continue
    const b = node.box
    const deg = b.rotationDeg ?? 0
    // Konva transform order is translate(origin) → rotate → scale(flip): the local center
    // lands at origin + R(θ)·S·(w/2, h/2). Track where it goes under the old and new
    // angles and shift the origin by the difference (the flip part of the origin cancels).
    const vx = (b.flipH ? -1 : 1) * (b.w / 2)
    const vy = (b.flipV ? -1 : 1) * (b.h / 2)
    const orbit = (angleDeg: number) => {
      const t = (angleDeg * Math.PI) / 180
      return { x: vx * Math.cos(t) - vy * Math.sin(t), y: vx * Math.sin(t) + vy * Math.cos(t) }
    }
    const p0 = orbit(deg)
    const p1 = orbit(deg + deltaDeg)
    items.push({
      sourceId: id,
      box: {
        x: b.x + p0.x - p1.x,
        y: b.y + p0.y - p1.y,
        w: b.w,
        h: b.h,
        rotationDeg: (((deg + deltaDeg) % 360) + 360) % 360,
      },
      ...(groupId ? { groupId } : {}),
    })
  }
  if (!items.length) return
  // One IPC for the whole selection so a multi-rotate is a single undo step; top-level
  // elements keep the legacy batch semantics, in-group children go through the
  // editTransform-equivalent multi path (group-local boxes)
  const updated = items.every((it) => !it.groupId)
    ? await window.slidesApi.batchEditTransform({
        slideIndex: ctx.current,
        fitWidthPx: FIT_WIDTH,
        items: items.map((it) => ({
          sourceId: it.sourceId,
          xPx: it.box.x,
          yPx: it.box.y,
          wPx: it.box.w,
          hPx: it.box.h,
          rotationDeg: it.box.rotationDeg,
        })),
      })
    : await window.slidesApi.editTransformMulti({
        slideIndex: ctx.current,
        fitWidthPx: FIT_WIDTH,
        items: items.map((it) => ({
          sourceId: it.sourceId,
          xPx: it.box.x,
          yPx: it.box.y,
          wPx: it.box.w,
          hPx: it.box.h,
          rotationDeg: it.box.rotationDeg,
          ...(it.groupId ? { groupId: it.groupId } : {}),
        })),
      })
  if (updated) {
    ctx.applySlide(ctx.current, updated)
    ctx.setDirty(true)
  }
}

/** Stroke Eraser: the elements go; `keep` is the other strokes of ink objects that held several. */
export async function eraseInk(
  ctx: ActionCtx,
  sourceIds: string[],
  keep: InkStroke[] = [],
): Promise<void> {
  if (!sourceIds.length) return
  const updated = keep.length
    ? await window.slidesApi.replaceInk({
        slideIndex: ctx.current,
        remove: sourceIds,
        add: [],
        strokes: keep.map(inkmlStroke),
        fitWidthPx: FIT_WIDTH,
      })
    : await window.slidesApi.deleteElements({ slideIndex: ctx.current, sourceIds })
  if (updated) ctx.applySlide(ctx.current, updated)
}

/** Small / Medium / Segment Eraser lifted: the strokes its path touched give way to what is left of them. */
export async function eraseInkPath(
  ctx: ActionCtx,
  kind: Exclude<EraserKind, 'stroke'>,
  path: InkPoint[],
): Promise<void> {
  if (!ctx.slide) return
  const entries = inkNodesOf(ctx.slide).map((entry) => ({ entry, page: pageStroke(entry) }))
  const radius = ERASER_RADIUS[kind]
  const remove = new Set<string>()
  const add: InkStroke[] = []
  const untouched: Array<{ id: string; page: InkStroke }> = []
  for (const { entry, page } of entries) {
    const left =
      kind === 'segment'
        ? eraseSegment(
            page,
            entries.filter((other) => other.entry !== entry).map((other) => other.page),
            path,
            radius,
          )
        : erasePart(page, path, radius)
    if (!left) {
      untouched.push({ id: entry.node.sourceId, page })
      continue
    }
    remove.add(entry.node.sourceId)
    add.push(...left)
  }
  if (!remove.size) return
  // an ink object goes whole: its strokes the eraser missed are written again
  add.push(...untouched.filter((u) => remove.has(u.id)).map((u) => u.page))
  const updated = await window.slidesApi.replaceInk({
    slideIndex: ctx.current,
    remove: [...remove],
    add: add
      .filter((stroke) => !stroke.brush)
      .map((stroke) => {
        const { base64, xPx, yPx, wPx, hPx, payload } = rasterizeStroke(stroke)
        return { base64, xPx, yPx, wPx, hPx, payload }
      }),
    strokes: add.filter((stroke) => stroke.brush).map(inkmlStroke),
    fitWidthPx: FIT_WIDTH,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}

/** Lasso Select lifted: the ink inside the loop becomes the selection, ready to move or delete. */
export function lassoInk(ctx: ActionCtx, loop: InkPoint[]): void {
  if (!ctx.slide) return
  const ids = lassoHits(inkNodesOf(ctx.slide), loop)
  if (!ids.length) return
  ctx.setInkTool('select')
  ctx.setSelectedIds(ids)
}

/** Review > Hide Ink > Delete All Ink on Slide / in Presentation, one undo step. */
export async function deleteAllInk(ctx: ActionCtx, scope: 'slide' | 'presentation'): Promise<void> {
  const targets = ctx.slides
    .map((slide, slideIndex) => ({
      slideIndex,
      sourceIds: inkSourceIds(inkNodesOf(slide)),
    }))
    .filter(
      (t) => t.sourceIds.length > 0 && (scope === 'presentation' || t.slideIndex === ctx.current),
    )
  if (!targets.length) return
  const updated = await window.slidesApi.deleteInk(targets)
  if (!updated) return
  ctx.setSlides(updated)
  ctx.setSelectedIds(ctx.selectedIds.filter((id) => !targets.some((t) => t.sourceIds.includes(id))))
  ctx.setDirty(true)
  ctx.setStatus(t('appStatusInkCleared'))
}
