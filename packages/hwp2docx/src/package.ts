/**
 * HWPX container access: an OCF-style zip (`mimetype` = application/hwp+zip,
 * Contents/content.hpf as the OPF manifest + spine, Contents/header.xml for the
 * shared style tables, Contents/sectionN.xml for the body, BinData/* for
 * embedded pictures). Every part is inflated through a size cap, the same
 * zip-bomb rule the ODF filters follow.
 */

import { MarkupPackage, type MarkupPart } from '../../core-wasm/src/markup'
import { attr, descendants, parseXmlBytes, type XNode } from './xml'

/** one part may inflate to at most this many bytes */
export const MAX_HWPX_PART_BYTES = 64 * 1024 * 1024

export type HwpConvertErrorCode = 'unreadable' | 'not-hwpx' | 'hwp-binary' | 'no-body'

export class HwpConvertError extends Error {
  constructor(readonly code: HwpConvertErrorCode) {
    super(`hwpx import failed: ${code}`)
    this.name = 'HwpConvertError'
  }
}

export interface HwpxPackage {
  header: XNode[]
  /** section roots in spine order */
  sections: XNode[][]
  /** BinData bytes + declared media type by manifest id (hc:img binaryItemIDRef) */
  readBinary: (id: string) => Promise<{ bytes: Uint8Array; mediaType: string; path: string } | null>
}

const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0]

/**
 * inflate while counting what actually comes out (a header can under-declare);
 * the zip is read as JSZip reads it, so a part that inflates short of what it
 * declares fails with JSZip's own error
 */
function inflateCapped(entry: MarkupPart): Promise<Uint8Array> {
  if (entry.declaredSize > MAX_HWPX_PART_BYTES) {
    return Promise.reject(new HwpConvertError('unreadable'))
  }
  try {
    const bytes = entry.read(MAX_HWPX_PART_BYTES)
    if (bytes === 'over') return Promise.reject(new HwpConvertError('unreadable'))
    return Promise.resolve(bytes)
  } catch (err) {
    return Promise.reject(err as Error)
  }
}

async function readXmlPart(zip: MarkupPackage, path: string): Promise<XNode[] | null> {
  const entry = zip.file(path)
  if (!entry) return null
  try {
    return parseXmlBytes(await inflateCapped(entry))
  } catch {
    return null
  }
}

/** true for an HWP 5.x binary (OLE compound file) — often served under a .hwpx name */
export function isHwpBinary(bytes: Uint8Array): boolean {
  return OLE_MAGIC.every((byte, index) => bytes[index] === byte)
}

export async function loadHwpxPackage(bytes: Uint8Array): Promise<HwpxPackage> {
  if (isHwpBinary(bytes)) throw new HwpConvertError('hwp-binary')
  const zip = MarkupPackage.load(bytes)
  if (!zip) throw new HwpConvertError('unreadable')
  const mimetypeEntry = zip.file('mimetype')
  const mimetype = mimetypeEntry
    ? new TextDecoder().decode(await inflateCapped(mimetypeEntry)).trim()
    : ''
  if (mimetype && mimetype !== 'application/hwp+zip' && mimetype !== 'application/haansofthwpx') {
    throw new HwpConvertError('not-hwpx')
  }

  // manifest + spine (Contents/content.hpf); fall back to sectionN order
  const manifest = new Map<string, { href: string; mediaType: string }>()
  const spine: string[] = []
  const hpf = await readXmlPart(zip, 'Contents/content.hpf')
  if (hpf) {
    for (const item of descendants(hpf, 'opf:item')) {
      const id = attr(item, 'id')
      const href = attr(item, 'href')
      if (id && href) manifest.set(id, { href, mediaType: attr(item, 'media-type') ?? '' })
    }
    for (const ref of descendants(hpf, 'opf:itemref')) {
      const idref = attr(ref, 'idref')
      const href = idref ? manifest.get(idref)?.href : undefined
      if (href && /section\d+\.xml$/i.test(href)) spine.push(href)
    }
  }
  if (spine.length === 0) {
    const found = zip
      .paths()
      .filter((name) => /^Contents\/section\d+\.xml$/i.test(name))
      .sort((a, b) => Number(a.match(/(\d+)\.xml$/i)![1]) - Number(b.match(/(\d+)\.xml$/i)![1]))
    spine.push(...found)
  }
  if (!mimetype && spine.length === 0) throw new HwpConvertError('not-hwpx')

  const header = await readXmlPart(zip, 'Contents/header.xml')
  if (!header) throw new HwpConvertError('unreadable')
  const sections: XNode[][] = []
  for (const href of spine) {
    const path =
      href.startsWith('Contents/') || href.startsWith('/') ? href.replace(/^\//, '') : href
    const root = (await readXmlPart(zip, path)) ?? (await readXmlPart(zip, `Contents/${path}`))
    if (root) sections.push(root)
  }
  if (sections.length === 0) throw new HwpConvertError('no-body')

  const readBinary: HwpxPackage['readBinary'] = async (id) => {
    const item = manifest.get(id)
    const candidates = item ? [item.href] : []
    // producers without a manifest entry still name the file after the id
    if (!item) {
      for (const name of zip.paths()) {
        if (name.startsWith('BinData/') && name.slice(8).replace(/\.[^.]+$/, '') === id) {
          candidates.push(name)
        }
      }
    }
    for (const path of candidates) {
      const entry = zip.file(path) ?? zip.file(path.replace(/^\//, ''))
      if (!entry) continue
      try {
        return { bytes: await inflateCapped(entry), mediaType: item?.mediaType ?? '', path }
      } catch {
        return null
      }
    }
    return null
  }

  return { header, sections, readBinary }
}
