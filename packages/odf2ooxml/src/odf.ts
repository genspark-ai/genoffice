/**
 * ODF package loading: the zip container, its two XML parts, and the body
 * lookup both converters share. A file is accepted by the shape of its
 * `office:body` (the mimetype entry lies too often to be trusted), and any
 * structural surprise — missing part, malformed XML, an entry too large to
 * inflate — returns null so the caller reports an unreadable file instead of
 * converting half of one.
 */

import { MarkupPackage, type MarkupPart } from '../../core-wasm/src/markup'
import { XNode, firstChild, nodeChildren, nodeName, parseOdfXmlBytes } from './xml'

/** why a conversion gave up; the app maps every code to a message */
export class OdfConvertError extends Error {
  constructor(public readonly code: 'unreadable' | 'not-a-text-document' | 'not-a-presentation') {
    super(code)
    this.name = 'OdfConvertError'
  }
}

/**
 * The largest a single zip entry may inflate to. 64 MiB is the bound the rest
 * of the repo puts on decompression; a part past it is refused on the size the
 * archive declares, so a bomb costs a lookup rather than the heap.
 */
export const MAX_ODF_PART_BYTES = 64 * 1024 * 1024

function exceedsCap(entry: MarkupPart): boolean {
  return entry.declaredSize > MAX_ODF_PART_BYTES
}

/**
 * Inflate an entry while counting what actually comes out: a local header can
 * declare less than the stream yields, so the declared-size gate alone would
 * let a mislabelled part through. The zip is read as JSZip reads it: a part
 * that inflates short of what it declares fails with JSZip's error.
 */
function inflateCapped(entry: MarkupPart): Uint8Array {
  const bytes = entry.read(MAX_ODF_PART_BYTES)
  if (bytes === 'over') throw new OdfConvertError('unreadable')
  return bytes
}

/**
 * JSZip delivered a part over as many turns as it has 16 KiB input chunks;
 * pictures read side by side (an .odp's slides) finish in that order, so
 * the reads here wait as many turns before they answer.
 */
async function turns(entry: MarkupPart): Promise<void> {
  for (let n = entry.rounds; n > 0; n--) await undefined
}

/** an XML part's bytes, or null where it is too large or cannot be inflated */
function inflateXml(entry: MarkupPart): Uint8Array | null {
  if (exceedsCap(entry)) return null
  try {
    return inflateCapped(entry)
  } catch {
    return null
  }
}

/** the bytes decode to no text at all (`new TextDecoder().decode(bytes) === ''`) */
function decodesEmpty(bytes: Uint8Array): boolean {
  return (
    bytes.length === 0 ||
    (bytes.length === 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf)
  )
}

export interface OdfPackage {
  contentRoots: XNode[]
  stylesRoots: XNode[] | null
  /** read one zip entry by its path as spelled in xlink:href */
  read: (path: string) => Promise<Uint8Array | null>
}

export async function loadOdfPackage(bytes: Uint8Array): Promise<OdfPackage | null> {
  const zip = MarkupPackage.load(bytes)
  if (!zip) return null
  const contentEntry = zip.file('content.xml')
  if (!contentEntry) return null
  const content = inflateXml(contentEntry)
  if (!content || decodesEmpty(content)) return null
  const contentRoots = parseOdfXmlBytes(content)
  if (!contentRoots) return null
  const stylesEntry = zip.file('styles.xml')
  let stylesXml: Uint8Array | null = null
  if (stylesEntry) {
    stylesXml = inflateXml(stylesEntry)
    if (stylesXml === null) return null
  }
  const stylesRoots = stylesXml && !decodesEmpty(stylesXml) ? parseOdfXmlBytes(stylesXml) : null
  return {
    contentRoots,
    stylesRoots,
    read: async (path: string) => {
      const clean = path.replace(/^\.\//, '')
      const entry = zip.file(clean) ?? zip.file(decodeURIComponent(clean))
      if (!entry) return null
      if (exceedsCap(entry)) {
        // Unlike a missing entry, which only costs the caller this one image, a
        // part this large is a file the app cannot convert: say so instead of
        // inflating it or silently handing back a document with holes in it.
        throw new OdfConvertError('unreadable')
      }
      await turns(entry)
      try {
        return inflateCapped(entry)
      } catch (err) {
        if (err instanceof OdfConvertError) throw err
        return null
      }
    },
  }
}

/** the office:text / office:presentation element under office:body, or null */
export function odfBody(
  pack: OdfPackage,
  kind: 'office:text' | 'office:presentation',
): XNode | null {
  for (const root of pack.contentRoots) {
    const body = firstChild(root, 'office:body')
    if (!body) continue
    const element = firstChild(body, kind)
    if (element) return element
  }
  return null
}

/** the office:automatic-styles element of a document part (content.xml or styles.xml) */
export function automaticStyles(pack: OdfPackage): XNode[] {
  const out: XNode[] = []
  for (const root of [...pack.contentRoots, ...(pack.stylesRoots ?? [])]) {
    const node = firstChild(root, 'office:automatic-styles')
    if (node) out.push(node)
  }
  return out
}

/** element children only, with their names — the body walkers' main iteration */
export function childElements(node: XNode): Array<{ name: string; node: XNode }> {
  const out: Array<{ name: string; node: XNode }> = []
  for (const child of nodeChildren(node)) {
    const name = nodeName(child)
    if (name && name !== '#comment') out.push({ name, node: child })
  }
  return out
}
