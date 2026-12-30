/** A film's pictures: the deck's and the ones made for it, by the id its script names them by. */
const MAX_PICTURE_PX = 1920

export interface FilmPicture {
  url: string
  img: HTMLImageElement
  /** Where a made picture can be fetched from, to make another that matches it */
  ref?: string
}

/** The film's pictures as bitmaps a worker can be handed, no larger than a frame needs. */
export async function filmPictures(
  pictures: Map<string, FilmPicture>,
): Promise<Record<string, ImageBitmap>> {
  const out: Record<string, ImageBitmap> = {}
  for (const [id, { img }] of pictures) {
    const s = Math.min(1, MAX_PICTURE_PX / Math.max(img.naturalWidth, img.naturalHeight))
    try {
      out[id] = await createImageBitmap(img, {
        resizeWidth: Math.max(1, Math.round(img.naturalWidth * s)),
        resizeHeight: Math.max(1, Math.round(img.naturalHeight * s)),
        resizeQuality: 'high',
      })
    } catch {
      // a picture that does not decode is one the film goes without
    }
  }
  return out
}
