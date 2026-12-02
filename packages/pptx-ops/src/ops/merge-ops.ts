/**
 * Merge Shapes: boolean combination of shape outlines. The first id becomes the
 * result (custom geometry in an unrotated box) and keeps its formatting; the
 * other sources are deleted. Fragment adds one text-less copy per extra piece.
 */
import {
  deleteElement,
  duplicateShapeAbove,
  elementDurableId,
  isConnectorXml,
  matchesElementRef,
  setShapeCustomGeometry,
  updateConnectorsForMoved,
  type Slide,
  type SlideElement,
} from '@genoffice/pptx-engine'
import {
  isConnectorPreset,
  MERGE_MODES,
  mergeOutlines,
  shapeOutline,
  type MergedShape,
  type MergeMode,
  type ShapeOutline,
} from '@genoffice/pptx-render'
import {
  GuidedError,
  register,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

const NAME = 'mergeShapes'

function sourceKind(el: SlideElement): string | null {
  if (el.type !== 'text' && el.type !== 'shape') return `a ${el.type}`
  if (isConnectorXml(el.anchor.originalXml) || isConnectorPreset(el.presetGeometry)) {
    return 'a line or connector'
  }
  if (el.noGeometry) return 'a placeholder without geometry'
  return null
}

function resolveSources(
  ctx: OpContext,
  op: Op,
): { slide: Slide; els: SlideElement[]; outlines: ShapeOutline[]; mode: MergeMode } {
  const { index, slide } = resolveSlide(ctx, op)
  if (!MERGE_MODES.includes(op.mode as MergeMode)) {
    throw new GuidedError(`op "${NAME}" needs "mode": ${MERGE_MODES.join('/')}.`)
  }
  const ids = op.ids
  if (!Array.isArray(ids) || ids.length < 2 || ids.some((id) => typeof id !== 'string' || !id)) {
    throw new GuidedError(
      `op "${NAME}" needs "ids": at least two element ids on slide ${index} (the first one gives the result its formatting).`,
    )
  }
  const els: SlideElement[] = []
  const outlines: ShapeOutline[] = []
  for (const id of ids as string[]) {
    const el = slide.elements.find((x) => matchesElementRef(x, id))
    if (!el) {
      const available = slide.elements
        .map((x) => {
          const durable = elementDurableId(x)
          return durable ? `${x.id} (${durable})` : x.id
        })
        .join(', ')
      throw new GuidedError(
        `op "${NAME}": no element "${id}" on slide ${index}. Available: [${available}].`,
      )
    }
    if (els.includes(el)) {
      throw new GuidedError(`op "${NAME}": "ids" lists element "${id}" more than once.`)
    }
    const kind = sourceKind(el)
    let outline: ShapeOutline | null = null
    if (!kind) {
      try {
        outline = shapeOutline(el)
      } catch {
        outline = null
      }
    }
    if (!outline) {
      throw new GuidedError(
        `op "${NAME}": element "${id}" is ${kind ?? 'a shape without a closed outline'} — only shapes and text boxes with a closed outline can be merged (ungroup groups first).`,
      )
    }
    els.push(el)
    outlines.push(outline)
  }
  return { slide, els, outlines, mode: op.mode as MergeMode }
}

function applyPiece(slide: Slide, el: SlideElement, piece: MergedShape): void {
  el.transform = { ...el.transform, offset: piece.box, rot: 0, flipH: false, flipV: false }
  el.dirtyTransform = true
  if (!setShapeCustomGeometry(slide, el.id, piece.path)) {
    throw new GuidedError(`op "${NAME}": element "${el.id}" could not take a custom geometry.`)
  }
}

register({
  name: NAME,
  validate(op, ctx) {
    resolveSources(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { slide, els, outlines, mode } = resolveSources(ctx, op)
    let pieces: MergedShape[]
    try {
      pieces = mergeOutlines(outlines, mode)
    } catch {
      throw new GuidedError(
        `op "${NAME}": the outlines could not be combined (degenerate or self-overlapping geometry). Nothing was changed.`,
      )
    }
    if (!pieces.length) {
      throw new GuidedError(
        `op "${NAME}": "${mode}" leaves nothing — ${
          mode === 'intersect' ? 'the shapes have no common area' : 'the result has no area'
        }. Nothing was changed.`,
      )
    }
    const first = els[0]!
    const created: string[] = []
    // Each copy lands directly above `first`, so walking backwards keeps piece order
    for (let i = pieces.length - 1; i >= 1; i--) {
      const copy = duplicateShapeAbove(slide, first.id)
      if (!copy) throw new GuidedError(`op "${NAME}": element "${first.id}" could not be copied.`)
      applyPiece(slide, copy, pieces[i]!)
      created.unshift(copy.id)
    }
    applyPiece(slide, first, pieces[0]!)
    const removed = els.slice(1).map((el) => el.id)
    for (const id of removed) {
      if (!deleteElement(ctx.opened, slide, id)) {
        throw new GuidedError(`op "${NAME}": element "${id}" could not be removed.`)
      }
    }
    updateConnectorsForMoved(slide, [first.id])
    return {
      op,
      before: { removed },
      after: {
        mode,
        shapes: [first.id, ...created].map((id, i) => ({ id, box: pieces[i]!.box })),
      },
      ...(created.length ? { created } : {}),
    }
  },
})
