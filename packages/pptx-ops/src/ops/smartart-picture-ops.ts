/** A picture in a place of a real diagram in one of this app's picture layouts. */
import {
  diagramPictureAt,
  setDiagramPicture,
  type PassthroughElement,
} from '@genoffice/pptx-engine'
import {
  coerceBytes,
  dataUrlExt,
  GuidedError,
  register,
  resolveElement,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'
import { reqNodePath } from './smartart-ops'

/** The diagram and the place the op names: an item's, or with no `node` and `id` the diagram's one */
function reqPlace(ctx: OpContext, op: Op) {
  const { index, el } = resolveElement(ctx, op)
  const diagram = el.type === 'passthrough' ? (el as PassthroughElement).diagram : undefined
  if (!diagram) {
    throw new GuidedError(
      `op "${op.op}": element "${el.id}" is not a diagram this app can rewrite (a real diagram in one of its own layouts).`,
    )
  }
  const path =
    op.node === undefined && op.id === undefined
      ? undefined
      : reqNodePath(op, diagram.items, diagram.ids)
  const place = diagramPictureAt(ctx.opened, index, el.id, path)
  if (!place) {
    throw new GuidedError(
      `op "${op.op}": diagram "${el.id}" has no place for a picture ${path ? `in item [${path.join(', ')}]` : 'of its own; name an item with "node"'}. ` +
        'The picture layouts are radialList (one place, no "node"), verticalPictureAccentList, continuousPictureList and bendingPictureAccentList (one place a top-level item); a diagram another application made has a place only where its own presentation has one.',
    )
  }
  return { index, el, path, filled: place.filled }
}

register({
  name: 'setSmartArtPicture',
  validate(op, ctx) {
    const { el, filled } = reqPlace(ctx, op)
    if (op.remove === true) {
      if (!filled) {
        throw new GuidedError(
          `op "setSmartArtPicture": that place of diagram "${el.id}" has no picture to take out. Nothing was changed.`,
        )
      }
      return
    }
    if (typeof op.ext !== 'string' || !op.ext) {
      const hint = dataUrlExt(op.bytes)
      if (hint) op.ext = hint
    }
    op.bytes = coerceBytes(op.bytes, op.op, 'bytes')
    if (typeof op.ext !== 'string' || !op.ext) {
      throw new GuidedError(
        'op "setSmartArtPicture" needs "ext": the image extension, or "remove": true.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el, path } = reqPlace(ctx, op)
    const r = setDiagramPicture(
      ctx.opened,
      index,
      el.id,
      path,
      op.remove === true
        ? null
        : { bytes: coerceBytes(op.bytes, op.op, 'bytes'), ext: String(op.ext) },
    )
    if (!r) {
      throw new GuidedError(
        `op "setSmartArtPicture": the format ".${String(op.ext)}" is not one this app embeds. Nothing was changed.`,
      )
    }
    return { op, after: { elementId: r.elementId } }
  },
})
