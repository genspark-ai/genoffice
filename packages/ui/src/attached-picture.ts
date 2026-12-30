import type { AgentImage } from '@genoffice/agent-core'

/** A picture pasted into an AI message box, as the model is sent it. */
export interface AttachedPicture {
  id: string
  name: string
  sizeBytes: number
  image: AgentImage
}

/** the most pictures one message carries, images past it are left out */
export const MAX_ATTACHED = 20
// the longest side a vision model reads without scaling the picture down itself
const MAX_SIDE = 1568
// the types every vision model takes as they are
const SENT_AS_IS = new Set(['image/png', 'image/jpeg', 'image/webp', 'image/gif'])
const MAX_BYTES = 3.5 * 1024 * 1024

export const pictureUrl = ({ image }: AttachedPicture) =>
  `data:${image.mime};base64,${image.base64}`

function dataUrl(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(reader.result as string)
    reader.onerror = () => reject(reader.error ?? new Error('Unreadable file'))
    reader.readAsDataURL(file)
  })
}

/** Reads a pasted file as a picture; rejects where it is not one. One too large to send is drawn smaller, as JPEG. */
export async function attachPicture(file: File): Promise<AttachedPicture> {
  const url = URL.createObjectURL(file)
  try {
    const picture = new Image()
    await new Promise((resolve, reject) => {
      picture.onload = resolve
      picture.onerror = () => reject(new Error('Not a picture'))
      picture.src = url
    })
    const { naturalWidth, naturalHeight } = picture
    const scale = Math.min(1, MAX_SIDE / Math.max(naturalWidth, naturalHeight, 1))
    const width = Math.max(1, Math.round(naturalWidth * scale))
    const height = Math.max(1, Math.round(naturalHeight * scale))
    let mime = file.type
    let src: string
    if (scale === 1 && SENT_AS_IS.has(mime) && file.size <= MAX_BYTES) {
      src = await dataUrl(file)
    } else {
      const canvas = document.createElement('canvas')
      canvas.width = width
      canvas.height = height
      const context = canvas.getContext('2d')!
      // JPEG has no transparency: what is see-through reads as paper
      context.fillStyle = '#ffffff'
      context.fillRect(0, 0, width, height)
      context.drawImage(picture, 0, 0, width, height)
      mime = 'image/jpeg'
      src = canvas.toDataURL(mime, 0.88)
    }
    const base64 = src.slice(src.indexOf(',') + 1)
    if (!base64) throw new Error('Not a picture')
    return {
      id: crypto.randomUUID(),
      name: file.name,
      sizeBytes: file.size,
      image: { base64, mime },
    }
  } finally {
    URL.revokeObjectURL(url)
  }
}
