/** The picture places of a diagram in one of this app's picture layouts: where they are and how one is filled. */
import type { ActionCtx } from './action-context'
import { t } from './i18n/locale'
import { samePath, smartArtEdit, type DiagramNode } from './smartart-design'

type Slot = NonNullable<DiagramNode['smartArt']['slots']>[number]

/** A frame with a hill and a sun in it, in a box of 24 */
export const PICTURE_ICON_PATH =
  'M3 4h18a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1zm1 2v9.6l4.3-4.3a1 1 0 0 1 1.4 0' +
  'l3.8 3.8 2.3-2.3a1 1 0 0 1 1.4 0L20 15.6V6H4zm11.5 1.5a1.75 1.75 0 1 1 0 3.5 1.75 1.75 0 0 1 0-3.5z'
export const PICTURE_ICON_BOX = 24

/** Where an empty place shows its icon: the middle of it, 0.4 of its shorter side across */
export function slotIconBox(slot: Slot): { x: number; y: number; size: number } {
  const size = 0.4 * Math.min(slot.w, slot.h)
  return { x: slot.x + (slot.w - size) / 2, y: slot.y + (slot.h - size) / 2, size }
}

/** The empty place whose icon is under a point of the diagram (group-local px) */
export function emptySlotAt(node: DiagramNode, x: number, y: number): Slot | null {
  for (const slot of [...(node.smartArt.slots ?? [])].reverse()) {
    if (slot.filled) continue
    const icon = slotIconBox(slot)
    if (x >= icon.x && x <= icon.x + icon.size && y >= icon.y && y <= icon.y + icon.size)
      return slot
  }
  return null
}

/**
 * The place the picture commands act on in the selected diagram: the picked item's, or
 * with no item picked the diagram's own one place. A locked diagram has it too: the caller
 * greys what would change it.
 */
export function smartArtPictureTarget(
  ctx: Pick<ActionCtx, 'selectedNode' | 'smartArtPick'>,
): { sourceId: string; path?: number[]; filled: boolean } | null {
  // a locked diagram still has the place: its menu entry shows, greyed
  const selected = ctx.selectedNode
  const node = selected?.type === 'group' && selected.smartArt ? selected : null
  const slots = node?.smartArt?.slots
  if (!node || !slots?.length) return null
  const pick = ctx.smartArtPick?.sourceId === node.sourceId ? ctx.smartArtPick.path : undefined
  const slot = pick ? slots.find((s) => samePath(s.path, pick)) : slots.find((s) => !s.path)
  return slot
    ? { sourceId: node.sourceId, ...(slot.path ? { path: slot.path } : {}), filled: slot.filled }
    : null
}

/** Pick an image file and put it in a place of the diagram; the item stays picked */
export async function fillSmartArtPicture(
  ctx: ActionCtx,
  sourceId: string,
  path?: number[],
): Promise<void> {
  const picked = await window.slidesApi.pickPictureFile()
  if (!picked) return
  const r = await smartArtEdit(ctx, sourceId, {
    kind: 'picture',
    ...(path ? { node: path } : {}),
    base64: picked.base64,
    ext: picked.ext,
  })
  if (!r) {
    ctx.setStatus(t('appStatusImageUnsupported', { ext: picked.ext }))
    return
  }
  if (path) ctx.latest().setSmartArtPick({ sourceId: r.sourceId, path })
}

/** Take the picture out of a place of the diagram */
export async function clearSmartArtPicture(
  ctx: ActionCtx,
  sourceId: string,
  path?: number[],
): Promise<void> {
  const r = await smartArtEdit(ctx, sourceId, {
    kind: 'picture',
    ...(path ? { node: path } : {}),
    remove: true,
  })
  if (r && path) ctx.latest().setSmartArtPick({ sourceId: r.sourceId, path })
}
