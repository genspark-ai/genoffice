const MAX_SIDE = 1600
const MAX_CHARS = 8_000_000

function load(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const image = new Image()
    image.onload = () => resolve(image)
    image.onerror = () => reject(new Error('Invalid image'))
    image.src = src
  })
}

/** A generated picture within what a board file carries per object: a larger one is drawn smaller, as JPEG. */
export async function fitPicture(
  src: string,
): Promise<{ src: string; width: number; height: number }> {
  const image = await load(src)
  const { naturalWidth: width, naturalHeight: height } = image
  const scale = Math.min(1, MAX_SIDE / Math.max(width, height))
  if (scale === 1 && src.length <= MAX_CHARS) return { src, width, height }
  const canvas = document.createElement('canvas')
  canvas.width = Math.round(width * scale)
  canvas.height = Math.round(height * scale)
  const context = canvas.getContext('2d')!
  // document content: JPEG has no transparency, and a board is white
  context.fillStyle = '#ffffff'
  context.fillRect(0, 0, canvas.width, canvas.height)
  context.drawImage(image, 0, 0, canvas.width, canvas.height)
  return { src: canvas.toDataURL('image/jpeg', 0.88), width: canvas.width, height: canvas.height }
}
