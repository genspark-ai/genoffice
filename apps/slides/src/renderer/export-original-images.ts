/**
 * PDF export keeps a JPEG as a JPEG only when the page carries its original
 * bytes; a picture redrawn on a canvas is stored lossless at full size.
 */
const JPEG_MEDIA_RE = /^genoffice-slide-media:.*[?&]mime=image%2Fjpe?g(?:&|$)/i
const FETCH_TIMEOUT_MS = 15_000
const CONCURRENCY = 4

const originals = new Map<string, string>()
let exportsInFlight = 0

/** Components of a baseline/extended/progressive JPEG; 0 for any other coding, which Chromium may not decode. */
export function jpegComponents(bytes: Uint8Array): number {
  if (bytes[0] !== 0xff || bytes[1] !== 0xd8) return 0
  let i = 2
  while (i + 9 < bytes.length) {
    if (bytes[i] !== 0xff) return 0
    const marker = bytes[i + 1]
    if (marker === 0xff) {
      i++
      continue
    }
    if (marker === 0xda || marker === 0xd9) return 0
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc)
      return marker <= 0xc2 ? bytes[i + 9] : 0
    i += 2 + ((bytes[i + 2] << 8) | bytes[i + 3])
  }
  return 0
}

function toDataUrl(bytes: Uint8Array): string {
  let binary = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return `data:image/jpeg;base64,${btoa(binary)}`
}

async function fetchOriginal(url: string): Promise<void> {
  const abort = new AbortController()
  const timer = setTimeout(() => abort.abort(), FETCH_TIMEOUT_MS)
  try {
    const res = await fetch(url, { signal: abort.signal })
    if (!res.ok) return
    const bytes = new Uint8Array(await res.arrayBuffer())
    // printToPDF stores a CMYK JPEG lossless anyway
    const components = jpegComponents(bytes)
    if (components === 1 || components === 3) originals.set(url, toDataUrl(bytes))
  } catch {
    // the picture keeps the canvas route
  } finally {
    clearTimeout(timer)
  }
}

export function originalImageHref(url: string): string | undefined {
  return originals.get(url)
}

/** Holds the deck's JPEG bytes for the length of one export. */
export async function withOriginalJpegs<T>(
  images: Iterable<HTMLImageElement>,
  run: () => Promise<T>,
): Promise<T> {
  exportsInFlight++
  try {
    const urls = new Set<string>()
    for (const img of images) {
      const url = img.currentSrc || img.src
      if (JPEG_MEDIA_RE.test(url) && !originals.has(url)) urls.add(url)
    }
    const queue = [...urls]
    await Promise.all(
      Array.from({ length: Math.min(CONCURRENCY, queue.length) }, async () => {
        for (let url = queue.pop(); url; url = queue.pop()) await fetchOriginal(url)
      }),
    )
    return await run()
  } finally {
    if (--exportsInFlight === 0) originals.clear()
  }
}
