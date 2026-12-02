/** Putting a picture in a place of a diagram of this app's picture layouts, and taking it out. */
import { foreignPicturePlace, withPresFill } from './dgm-foreign-pres'
import { dgmPictureSlots } from './dgm-layouts'
import { pictureFillXml, pictureKeyOf, readDgmPictures, syncDgmPictureRels } from './dgm-pictures'
import { afterDiagramEdit, ownDiagram } from './dgm-write'
import type { OpenedPptx } from './index'
import { addImageMediaAndRel } from './insert'
import type { Slide } from './types'

/** Width over height of an image, read from its header; undefined for a kind not read here */
export function imageAspect(bytes: Uint8Array): number | undefined {
  const b = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (b.length > 24 && b.readUInt32BE(0) === 0x89504e47)
    return b.readUInt32BE(16) / (b.readUInt32BE(20) || 1)
  if (b.length > 10 && b.toString('ascii', 0, 3) === 'GIF')
    return b.readUInt16LE(6) / (b.readUInt16LE(8) || 1)
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
    let at = 2
    while (at + 9 < b.length && b[at] === 0xff) {
      const marker = b[at + 1]!
      const size = b.readUInt16BE(at + 2)
      // a start of frame says the size; the markers between 0xc0 and 0xcf that are not one are tables
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc)
        return b.readUInt16BE(at + 7) / (b.readUInt16BE(at + 5) || 1)
      at += 2 + size
    }
  }
  return undefined
}

/**
 * The fill that shows an image in a place whole in one direction and cut evenly at both
 * ends of the other, as PowerPoint fills a place: the fill reaches past the shape there.
 */
export function croppedPictureFillXml(relId: string, image: number, place: number): string {
  const over = image / place
  const past = Math.round((over > 1 ? over - 1 : 1 / over - 1) * 50000)
  if (!Number.isFinite(past) || past <= 0) return pictureFillXml(relId)
  const rect = over > 1 ? `l="-${past}" r="-${past}"` : `t="-${past}" b="-${past}"`
  return pictureFillXml(relId).replace('<a:fillRect/>', `<a:fillRect ${rect}/>`)
}

/**
 * The place a picture goes in. Under this app's own definition it is the layout's; under
 * another application's it is the presentation point that application made for it.
 */
function placeOf(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  path?: readonly number[],
) {
  const d = ownDiagram(opened, slideIndex, elementId)
  const key = d ? pictureKeyOf(d.layout, d.data, path) : undefined
  if (!d || !key) return null
  const pres = d.foreign ? foreignPicturePlace(d.data, key) : undefined
  return d.foreign && !pres ? null : { d, key, pres }
}

/**
 * Whether a diagram has a place for a picture at `path` (an item of the top level; no path
 * for the one place of a layout that has one), and whether a picture is in it.
 */
export function diagramPictureAt(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  path?: readonly number[],
): { filled: boolean } | null {
  const at = placeOf(opened, slideIndex, elementId, path)
  return at ? { filled: readDgmPictures(at.d.data).has(at.key) } : null
}

/**
 * Put `image` in the picture place at `path`, or with null take the picture out. The image
 * is a part of the package that the data part and the drawing each name. Null when the
 * diagram has no such place, the image is of a kind this app does not embed, or there is
 * nothing to take out.
 */
export function setDiagramPicture(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  path: readonly number[] | undefined,
  image: { bytes: Uint8Array; ext: string } | null,
): { slide: Slide; elementId: string } | null {
  const at = placeOf(opened, slideIndex, elementId, path)
  if (!at) return null
  const { d, key, pres } = at
  const pictures = new Map(readDgmPictures(d.data))
  let fill: string | null = null
  if (image) {
    // the data part's own relationships name the image
    const added = addImageMediaAndRel(
      opened,
      { path: d.paths.data } as Slide,
      image.bytes,
      image.ext,
    )
    if (!added) return null
    const { cx, cy } = d.el.transform.offset
    const slot = dgmPictureSlots(d.layout, d.data, cx, cy).find((s) =>
      path ? s.item === path[0] : s.item == null,
    )
    const aspect = imageAspect(image.bytes)
    fill =
      slot && aspect && slot.cy > 0
        ? croppedPictureFillXml(added.rid, aspect, slot.cx / slot.cy)
        : pictureFillXml(added.rid)
    pictures.set(key, fill)
  } else if (!pictures.delete(key)) return null
  if (pres) {
    // the other application's own point takes the fill; its presentation stays its own
    const data = withPresFill(opened.archive.readText(d.paths.data) ?? d.data, pres, fill)
    if (!data) return null
    opened.archive.entries.set(d.paths.data, Buffer.from(data, 'utf8'))
    afterDiagramEdit(opened, d)
    syncDgmPictureRels(opened.archive, d.paths.data, d.paths.drawing)
  } else afterDiagramEdit(opened, d, pictures)
  return { slide: d.slide, elementId: d.el.id }
}
