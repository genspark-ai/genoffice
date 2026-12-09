/**
 * Core op set, batch 1: the smallest handler cores moved down into the
 * registry (deleteElement / setFill / setStroke). The matching IPC handlers
 * are now thin shims — surface translation (px→EMU, option normalization) and
 * RenderSlide rebuilding stay in the shim; validation, mutation, and the
 * journal record live here. Later batches migrate the remaining handlers the
 * same way.
 */
import {
  deleteElement as engineDeleteElement,
  deleteGroupMember,
  diagramLook,
  dissolveLoneMemberGroup,
  editGroupChildStroke,
  findGroupChild,
  isSchemeFillPatch,
  setElementFill,
  strokePatchToModel,
  type GradientFillPatch,
  type SchemeFillPatch,
  type StrokePatch,
  type TextElement,
} from '@genoffice/pptx-engine'
import {
  GuidedError,
  register,
  requireFinite,
  requireGradientStops,
  requireHexColor,
  requireSchemeColor,
  requireSchemeShade,
  formatDiagram,
  resolveDiagram,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type OpRecord,
} from './registry'

// ── deleteElement ───────────────────────────────────────────────────────
register({
  name: 'deleteElement',
  validate(op, ctx) {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      if (op.els !== undefined && (!Array.isArray(op.els) || op.els.length === 0)) {
        throw new GuidedError('op "deleteElement": "els" is a non-empty array of member ids.')
      }
      return
    }
    resolveElement(ctx, op, { allowPart: true })
  },
  apply(op, ctx): OpRecord {
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const refs = (Array.isArray(op.els) ? op.els : [op.target?.el]).map((ref) =>
        String(ref ?? ''),
      )
      // resolved before anything goes: a member can leave with a subgroup deleted earlier in the list
      const members = refs.flatMap((ref) => {
        const id = resolveGroupChildId(slide, groupId, ref)
        return findGroupChild(slide, groupId, id)?.child ?? []
      })
      if (!members.length) {
        throw new GuidedError(
          `op "deleteElement": no member "${refs.join('", "')}" in group "${groupId}".`,
        )
      }
      for (const member of members) {
        if (!slide.elements.some((e) => e.id === groupId)) break
        if (findGroupChild(slide, groupId, member.id)) {
          deleteGroupMember(ctx.opened, slide, groupId, member.id)
        }
      }
      dissolveLoneMemberGroup(ctx.opened, index, groupId)
      return { op, before: { type: members[0]!.type } }
    }
    const { slide, el } = resolveElement(ctx, op, { allowPart: true })
    if (!engineDeleteElement(ctx.opened, slide, el.id)) {
      throw new GuidedError(`op "deleteElement": element "${el.id}" could not be removed.`)
    }
    return { op, before: { type: el.type } }
  },
})

// ── setFill ─────────────────────────────────────────────────────────────
const diagramOnly = (name: string, what: string): GuidedError =>
  new GuidedError(`op "${name}": the steps of a diagram take ${what}, set for all of them at once.`)
const unchanged = (name: string, id: string): GuidedError =>
  new GuidedError(`op "${name}": diagram "${id}" already has this. Nothing was changed.`)

register({
  name: 'setFill',
  validate(op, ctx) {
    if (typeof op.fill === 'string') {
      if (op.fill !== 'none') requireHexColor(op.fill, 'setFill', 'fill')
    } else if (isSchemeFillPatch(op.fill)) {
      requireSchemeColor(op.fill, 'setFill', 'fill')
      requireSchemeShade((op.fill as { color?: unknown }).color, 'setFill', 'fill.color')
    } else if (typeof op.fill === 'object' && op.fill !== null) {
      const grad = op.fill as { stops?: unknown; angle?: unknown }
      requireGradientStops(grad.stops, 'setFill')
      if (grad.angle !== undefined) requireFinite(grad.angle, 'setFill', 'angle')
    } else {
      throw new GuidedError(
        'op "setFill" needs "fill": "none", a "#RRGGBB" color, a gradient patch object, or a theme color { scheme, lumMod?, lumOff?, color }.',
      )
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    if (resolveDiagram(ctx, op)) {
      // a theme-linked fill carries its resolved shade, which is what the diagram is drawn with
      // (the link to the theme is not kept: a diagram stores a plain colour)
      if (!isSchemeFillPatch(op.fill) && (typeof op.fill !== 'string' || op.fill === 'none'))
        throw diagramOnly('setFill', 'a solid fill colour')
      return
    }
    resolveElement(ctx, op, { types: ['text', 'shape'], allowPart: true })
  },
  apply(op, ctx): OpRecord {
    const fill = op.fill as string | GradientFillPatch | SchemeFillPatch
    const diagram = resolveDiagram(ctx, op)
    if (diagram) {
      if (
        !formatDiagram(ctx, op, diagram, {
          fill: isSchemeFillPatch(fill) ? fill.color : (fill as string),
        })
      ) {
        throw unchanged('setFill', diagram.el.id)
      }
      return { op, after: fill }
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!setElementFill(ctx.opened, slide, id, fill, { groupId })) {
        const found = findGroupChild(slide, groupId, id)
        const detail = found
          ? 'the child does not support fill'
          : `no child "${id}" in group "${groupId}"`
        throw new GuidedError(`op "setFill": ${detail}.`)
      }
      return { op, after: fill }
    }
    const { slide, el } = resolveElement(ctx, op, { types: ['text', 'shape'], allowPart: true })
    const before = (el as TextElement).fill
    if (!setElementFill(ctx.opened, slide, el.id, fill)) {
      throw new GuidedError(`op "setFill": element "${el.id}" does not support fill.`)
    }
    return { op, before, after: fill }
  },
})

// ── setStroke ───────────────────────────────────────────────────────────
register({
  name: 'setStroke',
  validate(op, ctx) {
    if (op.stroke !== null && (typeof op.stroke !== 'object' || Array.isArray(op.stroke))) {
      throw new GuidedError(
        'op "setStroke" needs "stroke": a stroke patch object, or null to remove the outline.',
      )
    }
    if (op.stroke !== null) {
      const patch = op.stroke as { color?: unknown; widthEmu?: unknown; gradient?: unknown }
      requireHexColor(patch.color, 'setStroke', 'stroke.color')
      requireFinite(patch.widthEmu, 'setStroke', 'stroke.widthEmu')
      if (patch.widthEmu <= 0) {
        throw new GuidedError('op "setStroke": "stroke.widthEmu" must be > 0 (12700 EMU = 1pt).')
      }
      const grad = patch.gradient as { stops?: unknown; angle?: unknown } | undefined
      if (grad !== undefined) {
        requireGradientStops(grad?.stops, 'setStroke')
        requireFinite(grad?.angle, 'setStroke', 'gradient.angle')
      }
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    const diagram = resolveDiagram(ctx, op)
    if (diagram) {
      // A pick the steps cannot take is refused before anything is written. An op carries a
      // whole outline, so what was picked is what differs from the outline they have.
      const stroke = op.stroke as (StrokePatch & { gradient?: unknown }) | null
      const now = diagramLook(diagram.el).line
      const other =
        !stroke ||
        !!stroke.gradient ||
        Math.abs(stroke.widthEmu - (now?.widthEmu ?? stroke.widthEmu)) > 1 ||
        (stroke.dash ?? 'solid') !== (now?.dash ?? 'solid') ||
        !!stroke.cap ||
        !!stroke.join ||
        (!!stroke.compound && stroke.compound !== 'sng')
      if (other) throw diagramOnly('setStroke', 'an outline colour')
      return
    }
    // Pictures are strokable too (picture border)
    resolveElement(ctx, op, { types: ['text', 'shape', 'picture'], allowPart: true })
  },
  apply(op, ctx): OpRecord {
    const patch = op.stroke as StrokePatch | null
    const diagram = resolveDiagram(ctx, op)
    if (diagram) {
      // the width and the dash of a step's outline are its quick style's, not a pick's
      const lineColor = (patch as { color: string }).color
      if (!formatDiagram(ctx, op, diagram, { lineColor })) {
        throw unchanged('setStroke', diagram.el.id)
      }
      return { op, after: patch }
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      if (!editGroupChildStroke(slide, groupId, id, patch)) {
        throw new GuidedError(
          `op "setStroke": no child "${id}" in group "${groupId}", or it does not support strokes.`,
        )
      }
      return { op, after: patch }
    }
    const { el } = resolveElement(ctx, op, { types: ['text', 'shape', 'picture'], allowPart: true })
    const te = el as TextElement
    const before = te.stroke
    te.stroke = patch ? strokePatchToModel(patch) : undefined
    te.dirtyStroke = true
    return { op, before, after: patch }
  },
})
