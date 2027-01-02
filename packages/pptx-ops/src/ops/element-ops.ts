/**
 * Element-family ops: geometry (transform/flip/connectors/reorder/grouping)
 * and element-level appearance (crop/opacity/geometry preset/anchor/link/
 * image fill). All coordinates are document-space EMU — px→EMU conversion is
 * surface translation and stays in the IPC shims.
 */
import {
  isConnectorXml,
  editGroupChildTransform,
  editPictureSrcRect,
  type PictureFrameChange,
  elementSpid,
  findGroupChild,
  toGroupMemberSpace,
  groupElements,
  reorderElement,
  findGroupMember,
  groupMemberRows,
  moveGroupMember,
  setGroupMemberNvProps,
  setElementNvProps,
  resizeTable,
  setElementConnection,
  setElementImageFill,
  setElementLink,
  setElementTextAnchor,
  setElementTextBodyProps,
  setGroupChildTextAnchor,
  setGroupChildTextBodyProps,
  type TextBodyPropsPatch,
  setElementEffects,
  setGroupChildEffects,
  type EffectsPatch,
  setElementRedaction,
  setPictureOpacity,
  formatPictures,
  type PictureFormatPatch,
  type PictureTarget,
  setShapePresetGeometry,
  has3dPatch,
  setGroupChildShapePresetGeometry,
  setShapeAdjustValues,
  setShapeCustomGeometry,
  setGroupChildShapeCustomGeometry,
  validCustGeomPath,
  type CustGeomPath,
  setGroupChildShapeAdjustValues,
  ungroupElement,
  type EmuRect,
  type ReorderDirection,
  type Slide,
  type SlideElement,
} from '@genoffice/pptx-engine'
import {
  coerceBytes,
  dataUrlExt,
  GuidedError,
  matchesElementRef,
  register,
  requireFinite,
  requireLinkTarget,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

function emuRect(op: Op, field = 'box'): EmuRect {
  const b = op[field] as Partial<EmuRect> | undefined
  if (
    !b ||
    typeof b.x !== 'number' ||
    typeof b.y !== 'number' ||
    typeof b.cx !== 'number' ||
    typeof b.cy !== 'number'
  ) {
    throw new GuidedError(`op "${op.op}" needs "${field}": an EMU rect {x, y, cx, cy}.`)
  }
  for (const k of ['x', 'y', 'cx', 'cy'] as const)
    requireFinite(b[k], op.op as string, `${field}.${k}`)
  if (b.cx < 0 || b.cy < 0) {
    throw new GuidedError(`op "${op.op}": "${field}.cx/cy" must be >= 0 (EMU).`)
  }
  // EMU are integers (ST_Coordinate); models happily compute thirds and halves
  return { x: Math.round(b.x), y: Math.round(b.y), cx: Math.round(b.cx), cy: Math.round(b.cy) }
}

// ── setTransform ────────────────────────────────────────────────────────
// Top-level: tables optionally redistribute their grid to the new frame
// (legacy parity: the single-element edit path resizes the grid, the batch
// path historically did not — resizeTableGrid keeps both behaviors intact).
// Group children take either a child-space EMU `box` (interactive drags — the
// shim owns that px translation) or a document-space `absBox` converted here
// at apply time (edit scripts — see the comment in apply).
register({
  name: 'setTransform',
  validate(op, ctx) {
    emuRect(op, op.group && op.absBox !== undefined ? 'absBox' : 'box')
    // rotDeg is coerced with Math.round(rotDeg * 60000) in apply — NaN/Infinity
    // would reach the xfrm rot attribute (angleAttr clamps Infinity to -2147483648)
    if (op.rotDeg !== undefined) requireFinite(op.rotDeg, 'setTransform', 'rotDeg')
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    resolveElement(ctx, op, { allowPart: true })
  },
  apply(op, ctx): OpRecord {
    const rotDeg = typeof op.rotDeg === 'number' ? op.rotDeg : 0
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      // absBox = document-space EMU, converted into the child coordinate system HERE,
      // against the group's live state — earlier ops in the same transaction may have
      // moved/resized the group, and a pre-transaction conversion would double-shift
      // the child. (`box` stays for callers that already speak child space, e.g. the
      // interactive drag shim.)
      let box: EmuRect
      if (op.absBox !== undefined) {
        const found = findGroupChild(slide, groupId, id)
        if (!found) {
          throw new GuidedError(`op "setTransform": no child "${id}" in group "${groupId}".`)
        }
        box = toGroupMemberSpace(found.grp, found.chain, emuRect(op, 'absBox'))
      } else {
        box = emuRect(op)
      }
      const flips = {
        ...(op.flipH !== undefined ? { flipH: !!op.flipH } : {}),
        ...(op.flipV !== undefined ? { flipV: !!op.flipV } : {}),
      }
      if (!editGroupChildTransform(slide, groupId, id, box, rotDeg, flips)) {
        throw new GuidedError(
          `op "setTransform": the child slice for "${id}" could not be located inside group "${groupId}".`,
        )
      }
      return { op, after: { ...box, rotDeg } }
    }
    const box = emuRect(op)
    const { slide, el } = resolveElement(ctx, op, { allowPart: true })
    const before = { ...el.transform.offset, rot: el.transform.rot }
    const isTable = el.type === 'table' && op.resizeTableGrid === true
    if (isTable) resizeTable(slide, el.id, box.cx, box.cy)
    el.transform = {
      ...el.transform,
      ...(op.flipH !== undefined ? { flipH: !!op.flipH } : {}),
      ...(op.flipV !== undefined ? { flipV: !!op.flipV } : {}),
      offset: {
        x: box.x,
        y: box.y,
        // resizeTable synced cx/cy to the redistributed sums
        cx: isTable ? el.transform.offset.cx : box.cx,
        cy: isTable ? el.transform.offset.cy : box.cy,
      },
      rot: Math.round(rotDeg * 60000),
    }
    el.dirtyTransform = true
    return { op, before, after: { ...box, rotDeg } }
  },
})

// ── setConnectorEndpoints ───────────────────────────────────────────────
// Box+flip re-derived from the two endpoints; attach/detach writes
// a:stCxn/a:endCxn so the connector follows later shape moves.
register({
  name: 'setConnectorEndpoints',
  validate(op, ctx) {
    const { el } = resolveElement(ctx, op)
    // No engine-side type gate: applied to a plain shape this would silently
    // rewrite its box
    if (!isConnectorXml(el.anchor.originalXml)) {
      throw new GuidedError(`op "setConnectorEndpoints": element "${el.id}" is not a connector.`)
    }
    for (const k of ['p1', 'p2'] as const) {
      const p = op[k] as { x?: unknown; y?: unknown } | undefined
      if (
        !p ||
        typeof p.x !== 'number' ||
        typeof p.y !== 'number' ||
        !Number.isFinite(p.x) ||
        !Number.isFinite(p.y)
      ) {
        throw new GuidedError(`op "setConnectorEndpoints" needs "${k}": an EMU point {x, y}.`)
      }
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op)
    const p1 = op.p1 as { x: number; y: number }
    const p2 = op.p2 as { x: number; y: number }
    // Resolve anchors before any mutation, so a late throw has nothing to undo
    const start = toRef(
      slide,
      'start',
      op.start as { targetId: string; idx: number } | null | undefined,
    )
    const end = toRef(slide, 'end', op.end as { targetId: string; idx: number } | null | undefined)
    const before = { ...el.transform.offset }
    el.transform = {
      ...el.transform,
      offset: {
        x: Math.min(p1.x, p2.x),
        y: Math.min(p1.y, p2.y),
        cx: Math.abs(p2.x - p1.x),
        cy: Math.abs(p2.y - p1.y),
      },
      rot: 0,
      flipH: p1.x > p2.x,
      flipV: p1.y > p2.y,
    }
    el.dirtyTransform = true
    setElementConnection(slide, el.id, { start, end })
    return { op, before, after: { p1, p2 } }
  },
})

// A bad targetId must not silently detach the end (null detaches explicitly)
function toRef(
  slide: Slide,
  which: 'start' | 'end',
  v: { targetId: string; idx: number } | null | undefined,
): { id: number; idx: number } | null | undefined {
  if (v === undefined) return undefined
  if (v === null) return null
  const target = slide.elements.find((x) => matchesElementRef(x, v.targetId))
  const spid = target ? elementSpid(target) : null
  if (spid == null) {
    throw new GuidedError(
      `op "setConnectorEndpoints": ${which}.targetId "${v.targetId}" does not resolve on this slide (null detaches explicitly).`,
    )
  }
  return { id: spid, idx: v.idx }
}

// ── flipElements ────────────────────────────────────────────────────────
register({
  name: 'flipElements',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (!Array.isArray(op.els) || op.els.length === 0) {
      throw new GuidedError('op "flipElements" needs "els": a non-empty element id array.')
    }
    if (op.axis !== 'h' && op.axis !== 'v') {
      throw new GuidedError('op "flipElements" needs "axis": "h" or "v".')
    }
  },
  apply(op, ctx): OpRecord {
    const { index, slide } = resolveSlide(ctx, op)
    const ids = (op.els as unknown[]).map(String)
    const groupId = op.group ? resolveGroup(op, index, slide.elements) : undefined
    // Any element with an a:xfrm can flip (picture/shape/text/group) — a
    // text/shape filter would silently drop pictures
    const targets = ids
      .map((id) => {
        if (groupId) {
          const childId = resolveGroupChildId(slide, groupId, id)
          const found = findGroupChild(slide, groupId, childId)
          return found ? { el: found.child, groupId } : null
        }
        const el = slide.elements.find((x) => matchesElementRef(x, id))
        return el ? { el, groupId: undefined } : null
      })
      .filter((hit): hit is { el: SlideElement; groupId?: string } => !!hit && !!hit.el.transform)
    if (targets.length === 0) {
      throw new GuidedError(
        `op "flipElements": none of [${ids.join(', ')}] are flippable on slide ${index}.`,
      )
    }
    for (const { el, groupId: gid } of targets) {
      const t = el.transform
      const flipH = op.axis === 'h' ? !t.flipH : !!t.flipH
      const flipV = op.axis === 'v' ? !t.flipV : !!t.flipV
      if (gid) {
        // Group children live inside the group's cached XML slice: patch that slice
        // and mark the slide's structure dirty, or the flip vanishes on save.
        editGroupChildTransform(slide, gid, el.id, t.offset, t.rot / 60000, { flipH, flipV })
      } else {
        t.flipH = flipH
        t.flipV = flipV
        el.dirtyTransform = true
      }
    }
    return { op, after: { flipped: targets.length } }
  },
})

// ── setPictureSrcRect ───────────────────────────────────────────────────
// Crop confirm may also shrink the element frame to the crop frame — one op,
// so a single undo restores frame and crop together.
register({
  name: 'setPictureSrcRect',
  validate(op, ctx) {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      if (op.box !== undefined) {
        throw new GuidedError(
          'op "setPictureSrcRect": a group member\'s frame is set with "frame" (fractions of its present frame), not "box".',
        )
      }
      if (op.frame !== undefined) {
        const f = op.frame as Record<string, unknown> | null
        const ok =
          !!f &&
          typeof f === 'object' &&
          ['l', 't', 'w', 'h'].every((k) => Number.isFinite(f[k])) &&
          (f.w as number) > 0 &&
          (f.h as number) > 0
        if (!ok) {
          throw new GuidedError(
            'op "setPictureSrcRect": "frame" must be {l,t,w,h}: the new left and top edges and the new size as fractions of the present frame, w and h above 0.',
          )
        }
      }
    } else {
      if (op.frame !== undefined) {
        throw new GuidedError(
          'op "setPictureSrcRect": "frame" is for a group member ("group"); a picture on the slide takes "box".',
        )
      }
      resolveElement(ctx, op)
    }
    // null removes the crop (the documented contract; the engine already handles it)
    if (op.srcRect !== null) {
      if (typeof op.srcRect !== 'object' || op.srcRect === undefined) {
        throw new GuidedError(
          'op "setPictureSrcRect" needs "srcRect": fractions {l, t, r, b}, or null to remove the crop.',
        )
      }
      const rect = op.srcRect as Record<string, unknown>
      for (const side of ['l', 't', 'r', 'b']) {
        if (rect[side] === undefined) continue
        requireFinite(rect[side], 'setPictureSrcRect', `srcRect.${side}`)
        if ((rect[side] as number) < -10 || (rect[side] as number) >= 1) {
          throw new GuidedError(
            `op "setPictureSrcRect": "srcRect.${side}" must be a fraction 0..1, or negative to leave the frame empty past that edge.`,
          )
        }
      }
      const num = (v: unknown) => (typeof v === 'number' ? v : 0)
      if (num(rect.l) + num(rect.r) >= 1 || num(rect.t) + num(rect.b) >= 1) {
        throw new GuidedError(
          'op "setPictureSrcRect": opposing crops must leave a visible strip (< 1 combined).',
        )
      }
    }
    if (op.box !== undefined) emuRect(op)
  },
  apply(op, ctx): OpRecord {
    const raw = op.srcRect as { l?: number; t?: number; r?: number; b?: number } | null
    const rect = raw && { l: raw.l ?? 0, t: raw.t ?? 0, r: raw.r ?? 0, b: raw.b ?? 0 }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      const frame = op.frame as PictureFrameChange | undefined
      if (!editPictureSrcRect(slide, id, rect, groupId, frame)) {
        throw new GuidedError(
          `op "setPictureSrcRect": no croppable picture "${id}" in group "${groupId}".`,
        )
      }
      return { op, after: op.srcRect }
    }
    const { slide, el } = resolveElement(ctx, op)
    if (!editPictureSrcRect(slide, el.id, rect)) {
      throw new GuidedError(
        `op "setPictureSrcRect": element "${el.id}" is not a croppable picture.`,
      )
    }
    if (op.box !== undefined) {
      const box = emuRect(op)
      el.transform = { ...el.transform, offset: box }
      el.dirtyTransform = true
    }
    return { op, after: op.srcRect }
  },
})

// ── setRedaction ───────────────────────────────────────────────────────
// Not guarded: this is how a mark is created, so refusing it would leave the
// reader no way to withhold anything. The write guard blocks the ops that
// *damage* a mark, not this one.
register({
  name: 'setRedaction',
  validate(op, ctx) {
    resolveElement(ctx, op)
    if (op.label != null && typeof op.label !== 'string') {
      throw new GuidedError(
        'op "setRedaction" needs "label": a non-empty string, or null to stop withholding.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op)
    const label = (op.label as string | null) ?? null
    if (!setElementRedaction(slide, el.id, label)) {
      throw new GuidedError(
        `op "setRedaction": element "${el.id}" is not a picture, or it already has that state. ` +
          `Text is withheld through the text-editing surface, which marks runs rather than the element.`,
      )
    }
    return { op, after: label }
  },
})

// ── setPictureOpacity ───────────────────────────────────────────────────
register({
  name: 'setPictureOpacity',
  validate(op, ctx) {
    resolveElement(ctx, op)
    requireFinite(op.opacity, 'setPictureOpacity', 'opacity') // NaN survives the engine clamp
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op)
    if (!setPictureOpacity(slide, el.id, op.opacity as number)) {
      throw new GuidedError(`op "setPictureOpacity": element "${el.id}" is not a picture.`)
    }
    return { op, after: op.opacity }
  },
})

// ── group members by their cNvPr id ─────────────────────────────────────
type MemberRow = ReturnType<typeof groupMemberRows>[number]

/**
 * With `group`, target.el names a member of that top-level group at any depth: its
 * element id, or the `id` of its `<p:cNvPr>` (as `e_<id>` too), which also reaches a
 * hidden member the outline leaves out.
 */
function resolveMember(
  ctx: OpContext,
  op: Op,
): { index: number; groupId: string; nvId: string; row: MemberRow } {
  const { index, slide } = resolveSlide(ctx, op)
  const groupId = resolveGroup(op, index, slide.elements)
  const grp = slide.elements.find((e) => e.id === groupId)!
  const ref = String(op.target?.el ?? '')
  const byModel = findGroupMember(slide, groupId, resolveGroupChildId(slide, groupId, ref))
  const nvId = byModel?.chain.at(-1)?.nvId ?? ref.replace(/^e_/, '')
  const find = (rows: MemberRow[]): MemberRow | undefined => {
    for (const row of rows) {
      const hit = row.nvId === String(nvId) ? row : row.children && find(row.children)
      if (hit) return hit
    }
    return undefined
  }
  const row = find(groupMemberRows(grp.anchor.originalXml))
  if (!row) {
    throw new GuidedError(`op "${op.op}": group "${groupId}" has no member "${ref}".`)
  }
  return { index, groupId, nvId: String(nvId), row }
}

/** One of the three object-property ops, on a top-level element or (with `group`) a member. */
function applyNvProps(
  ctx: OpContext,
  op: Op,
  patch: Parameters<typeof setElementNvProps>[3],
  already: string,
): OpRecord {
  if (op.group) {
    const { index, groupId, nvId } = resolveMember(ctx, op)
    const r = setGroupMemberNvProps(ctx.opened, index, groupId, nvId, patch)
    if (!r) throw new GuidedError(`op "${op.op}": member "${nvId}" ${already}.`)
    return { op, after: { elementId: r.groupId, member: nvId } }
  }
  const { index, el } = resolveElement(ctx, op)
  const r = setElementNvProps(ctx.opened, index, el.id, patch)
  if (!r) throw new GuidedError(`op "${op.op}": element "${el.id}" ${already}.`)
  return { op, after: { elementId: r.elementId } }
}

const resolveNvTarget = (ctx: OpContext, op: Op): void => {
  if (op.group) resolveMember(ctx, op)
  else resolveElement(ctx, op)
}

// ── reorderElement ──────────────────────────────────────────────────────
const REORDER_DIRS = ['front', 'back', 'forward', 'backward']

register({
  name: 'reorderElement',
  validate(op, ctx) {
    resolveNvTarget(ctx, op)
    const place = op.group && Number.isInteger(op.to) && (op.to as number) >= 0
    if (!place && !REORDER_DIRS.includes(String(op.dir))) {
      throw new GuidedError(
        'op "reorderElement" needs "dir": front/back/forward/backward (a group member also takes "to": its place among the members, 0 = back).',
      )
    }
  },
  apply(op, ctx): OpRecord {
    if (op.group) {
      const { index, groupId, nvId } = resolveMember(ctx, op)
      const to = Number.isInteger(op.to) ? (op.to as number) : (op.dir as ReorderDirection)
      const r = moveGroupMember(ctx.opened, index, groupId, nvId, to)
      if (!r) {
        throw new GuidedError(`op "reorderElement": member "${nvId}" is already at that place.`)
      }
      return { op, after: { elementId: r.groupId, member: nvId } }
    }
    const { slide, el } = resolveElement(ctx, op)
    if (!reorderElement(slide, el.id, op.dir as ReorderDirection)) {
      throw new GuidedError(`op "reorderElement": element "${el.id}" is already at that extreme.`)
    }
    return { op, after: op.dir }
  },
})

// ── setElementName / setElementHidden ───────────────────────────────────
register({
  name: 'setElementName',
  validate(op, ctx) {
    resolveNvTarget(ctx, op)
    if (typeof op.name !== 'string' || !op.name.trim()) {
      throw new GuidedError('op "setElementName" needs "name": a non-empty string.')
    }
  },
  apply(op, ctx): OpRecord {
    return applyNvProps(ctx, op, { name: (op.name as string).trim() }, 'already has that name')
  },
})

register({
  name: 'setElementHidden',
  validate(op, ctx) {
    resolveNvTarget(ctx, op)
    if (typeof op.hidden !== 'boolean') {
      throw new GuidedError('op "setElementHidden" needs "hidden": true or false.')
    }
  },
  apply(op, ctx): OpRecord {
    return applyNvProps(
      ctx,
      op,
      { hidden: op.hidden as boolean },
      `is already ${op.hidden ? 'hidden' : 'shown'}`,
    )
  },
})

register({
  name: 'setElementLocked',
  validate(op, ctx) {
    resolveNvTarget(ctx, op)
    if (typeof op.locked !== 'boolean') {
      throw new GuidedError('op "setElementLocked" needs "locked": true or false.')
    }
  },
  apply(op, ctx): OpRecord {
    return applyNvProps(
      ctx,
      op,
      { locked: op.locked as boolean },
      `is already ${op.locked ? 'locked' : 'unlocked'}`,
    )
  },
})

register({
  name: 'setElementAspectLock',
  validate(op, ctx) {
    resolveElement(ctx, op)
    if (typeof op.locked !== 'boolean') {
      throw new GuidedError('op "setElementAspectLock" needs "locked": true or false.')
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = resolveElement(ctx, op)
    const r = setElementNvProps(ctx.opened, index, el.id, { aspectLocked: op.locked as boolean })
    if (!r) {
      throw new GuidedError(
        `op "setElementAspectLock": the aspect ratio of element "${el.id}" is already ${op.locked ? 'locked' : 'free'}.`,
      )
    }
    return { op, after: { elementId: r.elementId } }
  },
})

// ── setElementAltText / formatPicture ───────────────────────────────────
register({
  name: 'setElementAltText',
  validate(op, ctx) {
    resolveElement(ctx, op)
    if (typeof op.text !== 'string') {
      throw new GuidedError('op "setElementAltText" needs "text": a string (empty removes it).')
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = resolveElement(ctx, op)
    const r = setElementNvProps(ctx.opened, index, el.id, { descr: (op.text as string).trim() })
    if (!r) {
      throw new GuidedError(`op "setElementAltText": element "${el.id}" already has that text.`)
    }
    return { op, after: { elementId: r.elementId } }
  },
})

register({
  name: 'formatPicture',
  validate(op, ctx) {
    if (!Array.isArray(op.targets)) resolveElement(ctx, op)
    const patch = op.patch as PictureFormatPatch | undefined
    if (!patch || typeof patch !== 'object') {
      throw new GuidedError(
        'op "formatPicture" needs "patch": lum / recolor / imageEffects / transparent / geometry / style / reset.',
      )
    }
    const fx = patch.imageEffects
    for (const v of [
      patch.lum?.bright,
      patch.lum?.contrast,
      patch.size?.cx,
      patch.size?.cy,
      fx?.saturation,
      fx?.colorTemp,
      fx?.artistic?.trans,
    ]) {
      if (v !== undefined) requireFinite(v, 'formatPicture', 'patch')
    }
  },
  apply(op, ctx): OpRecord {
    const index = resolveSlide(ctx, op).index
    const slide = ctx.opened.deck.slides[index]!
    const listed = op.targets as
      Array<{ el: string; group?: string; baked?: unknown; imageEffects?: unknown }> | undefined
    const targets: PictureTarget[] = (listed ?? [{ el: String(op.target?.el ?? '') }]).map((t) => {
      const groupId = t.group
        ? resolveGroup({ ...op, group: t.group }, index, slide.elements)
        : op.group && !listed
          ? resolveGroup(op, index, slide.elements)
          : undefined
      const own = {
        ...(t.baked ? { baked: t.baked as PictureTarget['baked'] } : {}),
        ...(t.imageEffects !== undefined
          ? { imageEffects: t.imageEffects as PictureTarget['imageEffects'] }
          : {}),
      }
      return groupId
        ? { elementId: String(t.el), groupId, ...own }
        : {
            elementId: resolveElement(ctx, { ...op, target: { ...op.target, el: t.el } }).el.id,
            ...own,
          }
    })
    const r = formatPictures(ctx.opened, index, targets, op.patch as PictureFormatPatch)
    if (!r) {
      throw new GuidedError(
        'op "formatPicture": no target is a picture, or each already looks that way.',
      )
    }
    return { op, after: { elementId: r.targets[0]!.elementId, targets: r.targets } }
  },
})

// ── groupElements / ungroupElement ──────────────────────────────────────
register({
  name: 'groupElements',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (!Array.isArray(op.els) || op.els.length < 2) {
      throw new GuidedError('op "groupElements" needs "els": at least two element ids.')
    }
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const r = groupElements(ctx.opened, index, (op.els as unknown[]).map(String))
    if (!r) {
      throw new GuidedError(
        `op "groupElements": the elements could not be grouped (check the ids exist and are shapes, text boxes, pictures, charts or embedded objects; tables and groups stay out).`,
      )
    }
    return { op, created: [r.groupId] }
  },
})

register({
  name: 'ungroupElement',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['group'] })
  },
  apply(op, ctx): OpRecord {
    const { index, el } = resolveElement(ctx, op, { types: ['group'] })
    if (!ungroupElement(ctx.opened, index, el.id)) {
      throw new GuidedError(`op "ungroupElement": group "${el.id}" could not be dissolved.`)
    }
    return { op, before: { group: el.id } }
  },
})

// ── setShapeGeometry / setTextAnchor / setLink ──────────────────────────
register({
  name: 'setShapeGeometry',
  validate(op, ctx) {
    if (typeof op.prst !== 'string' || !op.prst) {
      throw new GuidedError('op "setShapeGeometry" needs "prst": an OOXML preset geometry name.')
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    resolveElement(ctx, op)
  },
  apply(op, ctx): OpRecord {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setGroupChildShapePresetGeometry(slide, groupId, id, String(op.prst))) {
        throw new GuidedError(
          `op "setShapeGeometry": no child "${id}" in group "${groupId}", or it has no preset geometry.`,
        )
      }
      return { op, after: op.prst }
    }
    const { slide, el } = resolveElement(ctx, op)
    if (!setShapePresetGeometry(slide, el.id, String(op.prst))) {
      throw new GuidedError(`op "setShapeGeometry": element "${el.id}" has no preset geometry.`)
    }
    return { op, after: op.prst }
  },
})

register({
  name: 'setShapeAdjust',
  validate(op, ctx) {
    const adjust = op.adjust as Record<string, unknown> | undefined
    if (
      !adjust ||
      typeof adjust !== 'object' ||
      Array.isArray(adjust) ||
      Object.keys(adjust).length === 0 ||
      Object.values(adjust).some((v) => typeof v !== 'number' || !Number.isFinite(v))
    ) {
      throw new GuidedError(
        'op "setShapeAdjust" needs "adjust": a non-empty { gdName: number } map of avLst values.',
      )
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    resolveElement(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const adjust = op.adjust as Record<string, number>
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setGroupChildShapeAdjustValues(slide, groupId, id, adjust)) {
        throw new GuidedError(
          `op "setShapeAdjust": no child "${id}" in group "${groupId}", or it has no preset geometry.`,
        )
      }
      return { op, after: adjust }
    }
    const { slide, el } = resolveElement(ctx, op)
    if (!setShapeAdjustValues(slide, el.id, adjust)) {
      throw new GuidedError(`op "setShapeAdjust": element "${el.id}" has no preset geometry.`)
    }
    return { op, after: adjust }
  },
})

register({
  name: 'setShapeCustomGeometry',
  validate(op, ctx) {
    if (!validCustGeomPath(op.path)) {
      throw new GuidedError(
        'op "setShapeCustomGeometry" needs "path": { w, h, cmds:[{op:"M"|"L"|"C"|"Q"|"Z", pts:number[]}] } starting with "M" (pts: M/L 2, Q 4, C 6, Z 0).',
      )
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    resolveElement(ctx, op, { types: ['text', 'shape'] })
  },
  apply(op, ctx): OpRecord {
    const path = op.path as CustGeomPath
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setGroupChildShapeCustomGeometry(slide, groupId, id, path)) {
        throw new GuidedError(
          `op "setShapeCustomGeometry": no shape child "${id}" in group "${groupId}".`,
        )
      }
      return { op, after: path }
    }
    const { slide, el } = resolveElement(ctx, op, { types: ['text', 'shape'] })
    if (!setShapeCustomGeometry(slide, el.id, path)) {
      throw new GuidedError(`op "setShapeCustomGeometry": element "${el.id}" has no geometry.`)
    }
    return { op, after: path }
  },
})

register({
  name: 'setTextAnchor',
  validate(op, ctx) {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
    } else resolveElement(ctx, op)
    if (!['top', 'middle', 'bottom'].includes(String(op.anchor))) {
      throw new GuidedError('op "setTextAnchor" needs "anchor": top/middle/bottom.')
    }
  },
  apply(op, ctx): OpRecord {
    const anchor = op.anchor as 'top' | 'middle' | 'bottom'
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setGroupChildTextAnchor(slide, groupId, id, anchor)) {
        throw new GuidedError(
          `op "setTextAnchor": no child "${id}" with a text body in group "${groupId}".`,
        )
      }
      return { op, after: op.anchor }
    }
    const { slide, el } = resolveElement(ctx, op)
    if (!setElementTextAnchor(slide, el.id, anchor)) {
      throw new GuidedError(`op "setTextAnchor": element "${el.id}" has no text body.`)
    }
    return { op, after: op.anchor }
  },
})

register({
  name: 'setTextBodyProps',
  validate(op, ctx) {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
    } else {
      resolveElement(ctx, op)
    }
    const props = op.props as TextBodyPropsPatch | undefined
    if (
      !props ||
      (!props.vert &&
        !props.autofit &&
        !props.insets &&
        props.wrap === undefined &&
        props.numCol === undefined &&
        props.spcCol === undefined &&
        props.warp === undefined &&
        !(props.text3d && has3dPatch(props.text3d)))
    ) {
      throw new GuidedError(
        'op "setTextBodyProps" needs "props" with at least one of vert/autofit/insets/wrap/numCol/spcCol/warp/text3d.',
      )
    }
    if (props.warp && !/^text[A-Za-z0-9]+$/.test(String(props.warp.prst))) {
      throw new GuidedError(
        'op "setTextBodyProps": "warp.prst" must be a prstTxWarp name such as textArchUp (null removes the transform).',
      )
    }
    if (props.numCol !== undefined && !(Number.isFinite(props.numCol) && props.numCol >= 1)) {
      throw new GuidedError('op "setTextBodyProps": "numCol" must be a number from 1 to 16.')
    }
    if (props.vert && !['horz', 'eaVert', 'vert', 'vert270', 'wordArtVert'].includes(props.vert)) {
      throw new GuidedError(
        'op "setTextBodyProps": "vert" must be horz/eaVert/vert/vert270/wordArtVert.',
      )
    }
    if (props.autofit && !['none', 'shrink', 'resize'].includes(props.autofit)) {
      throw new GuidedError('op "setTextBodyProps": "autofit" must be none/shrink/resize.')
    }
  },
  apply(op, ctx): OpRecord {
    const props = op.props as TextBodyPropsPatch
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setGroupChildTextBodyProps(slide, groupId, id, props)) {
        throw new GuidedError(
          `op "setTextBodyProps": no child "${id}" with a text body in group "${groupId}".`,
        )
      }
      return { op, after: op.props }
    }
    const { slide, el } = resolveElement(ctx, op)
    if (!setElementTextBodyProps(slide, el.id, props)) {
      throw new GuidedError(`op "setTextBodyProps": element "${el.id}" has no text body.`)
    }
    return { op, after: op.props }
  },
})

register({
  name: 'setEffects',
  validate(op, ctx) {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
    } else resolveElement(ctx, op)
    const p = op.effects as EffectsPatch | undefined
    if (
      !p ||
      (p.shadow === undefined &&
        p.glow === undefined &&
        p.reflection === undefined &&
        p.softEdge === undefined &&
        !has3dPatch(p))
    ) {
      throw new GuidedError(
        'op "setEffects" needs "effects" with at least one of shadow/glow/reflection/softEdge/camera/lightRig/bevel/bevelBottom/material/extrusion/contour (null clears).',
      )
    }
    for (const [key, v] of [
      ['camera.prst', p.camera?.prst],
      ['lightRig.rig', p.lightRig?.rig],
      ['bevel.prst', p.bevel?.prst],
      ['bevelBottom.prst', p.bevelBottom?.prst],
      ['glow.scheme', p.glow?.scheme],
      ['material', p.material],
    ] as const) {
      if (v != null && !/^[A-Za-z0-9]+$/.test(String(v))) {
        throw new GuidedError(`op "setEffects": "effects.${key}" must be an OOXML preset name.`)
      }
    }
  },
  apply(op, ctx): OpRecord {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setGroupChildEffects(slide, groupId, id, op.effects as EffectsPatch)) {
        throw new GuidedError(
          `op "setEffects": child "${id}" of group "${groupId}" does not support effects.`,
        )
      }
      return { op, after: op.effects }
    }
    const { slide, el } = resolveElement(ctx, op)
    if (!setElementEffects(slide, el.id, op.effects as EffectsPatch)) {
      throw new GuidedError(`op "setEffects": element "${el.id}" does not support effects.`)
    }
    return { op, after: op.effects }
  },
})

register({
  name: 'setLink',
  validate(op, ctx) {
    requireLinkTarget('setLink', op.link)
    resolveElement(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index, el } = resolveElement(ctx, op)
    if (
      !setElementLink(ctx.opened, index, el.id, op.link as Parameters<typeof setElementLink>[3])
    ) {
      throw new GuidedError(`op "setLink": element "${el.id}" does not accept links.`)
    }
    return { op, after: op.link }
  },
})

// ── setImageFill ────────────────────────────────────────────────────────
// One target per op; the record's after.mediaPath lets the shim reuse the
// landed media part across a multi-target selection (one part, many rels).
register({
  name: 'setImageFill',
  validate(op, ctx) {
    const source = op.source as { bytes?: unknown; ext?: unknown; mediaPath?: unknown } | undefined
    if (!source || (!source.bytes && !source.mediaPath)) {
      throw new GuidedError(
        'op "setImageFill" needs "source": {bytes, ext} or {mediaPath} of an already-landed image.',
      )
    }
    if (source.bytes != null) {
      if (typeof source.ext !== 'string' || !source.ext) {
        const hint = dataUrlExt(source.bytes)
        if (hint) source.ext = hint
      }
      source.bytes = coerceBytes(source.bytes, 'setImageFill', 'source.bytes')
      if (typeof source.ext !== 'string' || !source.ext) {
        throw new GuidedError('op "setImageFill" needs "source.ext": the image extension.')
      }
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    resolveElement(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index, slide } = resolveSlide(ctx, op)
    const groupId = op.group ? resolveGroup(op, index, slide.elements) : undefined
    const rawId = String(op.target?.el ?? '')
    // Non-group refs may be durable too — the engine matches parse-time ids only
    const id = groupId ? resolveGroupChildId(slide, groupId, rawId) : resolveElement(ctx, op).el.id
    const used = setElementImageFill(
      ctx.opened,
      slide,
      id,
      op.source as Parameters<typeof setElementImageFill>[3],
      { tile: op.tile === true, ...(groupId ? { groupId } : {}) },
    )
    if (!used) {
      throw new GuidedError(`op "setImageFill": element "${id}" does not support a picture fill.`)
    }
    return { op, after: { mediaPath: used } }
  },
})
