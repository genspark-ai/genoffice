import { showToast } from '../components/toast-bus'
import { t } from '../i18n/locale'
import { imageSizeOf } from './picture-bytes'
import { storablePicture, type StoredPictureMime } from './picture-decode'

export interface PickedPicture {
  dataUrl: string
  base64: string
  mime: StoredPictureMime
  /** the SVG the bytes were drawn from */
  vectorUrl?: string
  /** the size the picture is shown at before anything fits it to its place */
  widthPx: number
  heightPx: number
  name: string
}

/**
 * Asks for a picture file and gives it in a form the save can write. A file
 * that is no picture, or cannot be read, is said so (a toast, unless the caller
 * has its own place for it); null then, and when nothing was picked.
 */
export async function pickStorablePicture(
  unreadable: () => void = () => showToast(t('ribbonImageLoadFail'), 'error'),
): Promise<PickedPicture | null> {
  const picked = await window.desktop.pickImage()
  if (!picked) return null
  try {
    const stored = picked.mime
      ? await storablePicture(`data:${picked.mime};base64,${picked.base64}`)
      : null
    const m = stored && /^data:(image\/(?:png|jpeg|gif));base64,(.*)$/s.exec(stored.dataUrl)
    if (!m) throw new Error('not a picture the document can hold')
    const size = stored.shown ?? (await imageSizeOf(stored.dataUrl))
    return {
      dataUrl: stored.dataUrl,
      base64: m[2],
      mime: m[1] as StoredPictureMime,
      ...(stored.vectorUrl ? { vectorUrl: stored.vectorUrl } : {}),
      widthPx: size.width,
      heightPx: size.height,
      name: picked.name,
    }
  } catch {
    unreadable()
    return null
  }
}
