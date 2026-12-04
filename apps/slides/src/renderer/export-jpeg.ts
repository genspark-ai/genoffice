/**
 * Original JPEG bytes for PDF export. Archive pictures reach the renderer as
 * `genoffice-slide-media:` URLs, and the SVG exporter re-encodes any non-data
 * source through a canvas as lossless PNG at full size, so a 2 MB camera photo
 * became ~35 MB of FlateDecode in the PDF. printToPDF passes a baseline or
 * progressive grey/RGB JPEG through as DCTDecode, so those keep their bytes;
 * every other picture keeps the canvas route.
 */

const SLIDE_MEDIA_JPEG_RE = /^genoffice-slide-media:.*[?&]mime=image%2Fjpe?g(?:&|$)/i
const FETCH_CONCURRENCY = 4
const FETCH_TIMEOUT_MS = 15_000

/**
 * True for a JPEG printToPDF can store as is: an SOF0/SOF1/SOF2 frame with 1 or 3
 * components. CMYK is stored losslessly anyway, and lossless/arithmetic-coded
 * frames do not decode in Chromium, so those stay on the canvas route.
 */
export function isPassthroughJpeg(bytes: Uint8Array): boolean {
  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) return false
  let off = 2
  while (off + 4 <= bytes.length) {
    if (bytes[off] !== 0xff) return false
    const marker = bytes[off + 1]!
    // fill bytes before a marker
    if (marker === 0xff) {
      off++
      continue
    }
    // standalone markers carry no length
    if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
      off += 2
      continue
    }
    // start of scan / end of image before any frame header
    if (marker === 0xda || marker === 0xd9) return false
    const segLen = (bytes[off + 2]! << 8) | bytes[off + 3]!
    if (segLen < 2 || off + 2 + segLen > bytes.length) return false
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      if (marker > 0xc2 || segLen < 8) return false
      const components = bytes[off + 9]
      return components === 1 || components === 3
    }
    off += 2 + segLen
  }
  return false
}

/** Chunked: spreading a large array into fromCharCode would blow the call stack. */
function bytesToBase64(bytes: Uint8Array): string {
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  }
  return btoa(bin)
}

async function fetchJpegDataUrl(url: string, timeoutMs: number): Promise<string | null> {
  try {
    const response = await fetch(url, { signal: AbortSignal.timeout(timeoutMs) })
    if (!response.ok) return null
    const bytes = new Uint8Array(await response.arrayBuffer())
    if (!isPassthroughJpeg(bytes)) return null
    return `data:image/jpeg;base64,${bytesToBase64(bytes)}`
  } catch {
    // unreadable or slow: the picture keeps the canvas route
    return null
  }
}

/**
 * Original bytes (as data URLs, keyed by source URL) of the slide-media JPEGs
 * among `urls`. Pictures that fail any check are simply absent from the map.
 */
export async function fetchExportJpegs(
  urls: Iterable<string>,
  opts: { concurrency?: number; timeoutMs?: number } = {},
): Promise<Map<string, string>> {
  const queue = [...new Set(urls)].filter((u) => SLIDE_MEDIA_JPEG_RE.test(u))
  const out = new Map<string, string>()
  const worker = async (): Promise<void> => {
    for (let url = queue.shift(); url !== undefined; url = queue.shift()) {
      const dataUrl = await fetchJpegDataUrl(url, opts.timeoutMs ?? FETCH_TIMEOUT_MS)
      if (dataUrl) out.set(url, dataUrl)
    }
  }
  const workers = Math.min(opts.concurrency ?? FETCH_CONCURRENCY, queue.length)
  await Promise.all(Array.from({ length: workers }, worker))
  return out
}
