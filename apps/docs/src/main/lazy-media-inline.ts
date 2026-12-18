import { LAZY_MEDIA_SCHEME } from '@genoffice/docx-engine/lazy-media'
import { atomicWriteVia } from '@genoffice/electron-utils/atomic-write'
import { open } from 'node:fs/promises'

type ReadMedia = (url: string) => Promise<{ body: Uint8Array; mime: string } | null>
// Part names are URI-encoded. Ampersand starts the closing &quot; in serialized CSS.
const mediaUrl = new RegExp(`${LAZY_MEDIA_SCHEME}://[^"\\s<>&]+`, 'g')

/**
 * Exported HTML leaves the app: every lazily served picture it references
 * must travel as bytes. Distinct URLs are read once; one the source cannot
 * serve any more keeps its reference (the export still opens, that picture
 * shows as missing, as it would in the editor).
 */
export async function inlineLazyMediaInHtml(html: string, read: ReadMedia): Promise<string> {
  const urls = [...new Set(html.match(mediaUrl) ?? [])]
  if (urls.length === 0) return html
  const dataUrls = new Map<string, string>()
  for (const url of urls) {
    const media = await read(url)
    if (media) {
      dataUrls.set(url, `data:${media.mime};base64,${Buffer.from(media.body).toString('base64')}`)
    }
  }
  return html.replace(mediaUrl, (url) => dataUrls.get(url) ?? url)
}

/** Reuse bytes already written for repeated pictures, even when far apart in the document. */
export async function writeStandaloneHtml(
  path: string,
  html: string,
  read: ReadMedia,
): Promise<void> {
  await atomicWriteVia(path, async (temp) => {
    // Positional reads replay earlier ranges. Every write appends, including on Windows.
    const file = await open(temp, 'ax+')
    const replay = Buffer.allocUnsafe(128 * 1024)
    const ranges = new Map<string, { start: number; end: number }>()
    let position = 0
    let cursor = 0
    const append = async (chunk: string | Buffer) => {
      await file.writeFile(chunk)
      position += Buffer.byteLength(chunk)
    }
    try {
      for (const match of html.matchAll(mediaUrl)) {
        const url = match[0]
        await append(html.slice(cursor, match.index))
        const range = ranges.get(url)
        if (range) {
          let offset = range.start
          while (offset <= range.end) {
            const count = Math.min(replay.length, range.end + 1 - offset)
            const { bytesRead } = await file.read(replay, 0, count, offset)
            if (!bytesRead) throw new Error('Unexpected end of staged HTML')
            await append(replay.subarray(0, bytesRead))
            offset += bytesRead
          }
        } else {
          const start = position
          const media = await read(url)
          if (media) {
            await append(`data:${media.mime};base64,`)
            const bytes = Buffer.from(
              media.body.buffer,
              media.body.byteOffset,
              media.body.byteLength,
            )
            // Complete triples ensure only the final base64 chunk can contain padding.
            const chunkSize = 3 * 32 * 1024
            for (let i = 0; i < bytes.length; i += chunkSize) {
              await append(bytes.toString('base64', i, i + chunkSize))
            }
          } else {
            await append(url)
          }
          ranges.set(url, { start, end: position - 1 })
        }
        cursor = match.index + url.length
      }
      await append(html.slice(cursor))
    } finally {
      await file.close()
    }
  })
}
