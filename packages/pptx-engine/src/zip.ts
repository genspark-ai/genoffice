/**
 * pptx package management — open the zip, archive the original by SHA-256, and read
 * parts and .rels.
 *
 * Byte fidelity: PackageArchive holds the original bytes of every entry; on save,
 * unmodified entries are written back byte-for-byte (handled by the patch layer).
 * This module only handles reading and metadata.
 */
import JSZip from 'jszip'
import { inflateZipWithinLimits } from '@genoffice/zip-gate'
import { createHash } from 'node:crypto'
import { XMLParser } from 'fast-xml-parser'
import type { SlideSize } from './types'
import { asXmlNode, canonicalizeNsPrefixes, xmlArray } from './xml-utils'

const relsParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  isArray: (name) => name === 'Relationship' || name === 'sldId' || name === 'Override',
})

export interface Relationship {
  id: string
  type: string
  target: string
  targetMode?: string
}

/** Shared with the CLI's pre-open check so both layers accept the same files. */
export const PPTX_ZIP_LIMITS = {
  maxParts: 10000,
  maxPartBytes: 512 * 1024 * 1024,
  maxTotalBytes: 1.5 * 1024 * 1024 * 1024,
} as const

/** Declared sizes from the central directory, checked before any part is inflated. */
export function assertZipWithinLimits(zip: JSZip): void {
  const files = Object.values(zip.files).filter((f) => !f.dir)
  if (files.length > PPTX_ZIP_LIMITS.maxParts) {
    throw new Error(
      `pptx rejected: ${files.length} parts exceeds the ${PPTX_ZIP_LIMITS.maxParts} limit`,
    )
  }
  let total = 0
  for (const file of files) {
    const size =
      (file as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0
    if (size > PPTX_ZIP_LIMITS.maxPartBytes) {
      throw new Error(
        `pptx rejected: part ${file.name} declares ${size} uncompressed bytes ` +
          `(limit ${PPTX_ZIP_LIMITS.maxPartBytes})`,
      )
    }
    if (size > 0) total += size
  }
  if (total > PPTX_ZIP_LIMITS.maxTotalBytes) {
    throw new Error(
      `pptx rejected: total uncompressed size ${total} exceeds the ` +
        `${PPTX_ZIP_LIMITS.maxTotalBytes} limit`,
    )
  }
}

/**
 * SHA-256 of the package, hex. WebCrypto where the platform has it: in the
 * browser build node:crypto is a script implementation, which spent over half
 * a second on the main thread hashing a 40 MB deck.
 */
async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const subtle = globalThis.crypto?.subtle
  if (subtle) {
    const digest = new Uint8Array(await subtle.digest('SHA-256', bytes as Uint8Array<ArrayBuffer>))
    return Array.from(digest, (b) => b.toString(16).padStart(2, '0')).join('')
  }
  return createHash('sha256').update(bytes).digest('hex')
}

/** parsed .rels parts, by the entry bytes they were read from (a write replaces the bytes) */
const relsByBytes = new WeakMap<Uint8Array, Map<string, Relationship>>()

function parseRels(xml: string): Map<string, Relationship> {
  const rels = new Map<string, Relationship>()
  const doc = asXmlNode(relsParser.parse(xml))
  const list = asXmlNode(doc.Relationships).Relationship
  for (const r of xmlArray(list)) {
    const id = String(r['@_Id'] ?? '')
    rels.set(id, {
      id,
      type: String(r['@_Type'] ?? ''),
      target: String(r['@_Target'] ?? ''),
      ...(r['@_TargetMode'] != null ? { targetMode: String(r['@_TargetMode']) } : {}),
    })
  }
  return rels
}

export class PackageArchive {
  private constructor(
    /** Original bytes of every entry, keyed by path inside the zip */
    readonly entries: Map<string, Uint8Array>,
    readonly originalHash: string,
  ) {}

  static async open(bytes: Uint8Array): Promise<PackageArchive> {
    const hashing = sha256Hex(bytes)
    // One metered pass with the platform inflater: a part inflating past what it
    // declares is refused at declared + 1 bytes (GH #759, measured at 1.2 GB of
    // RSS from a 1.1 MB deck), and what it inflates is what the deck keeps.
    const inflated = await inflateZipWithinLimits(bytes, PPTX_ZIP_LIMITS)
    const entries = new Map<string, Uint8Array>()
    for (const [name, data] of inflated) {
      entries.set(name, isXmlPart(name) ? canonicalXmlBytes(data) : data)
    }
    return new PackageArchive(entries, await hashing)
  }

  has(path: string): boolean {
    return this.entries.has(path)
  }

  /** Read a part as a UTF-8 string (for XML parts). */
  readText(path: string): string | null {
    const bytes = this.entries.get(path)
    if (!bytes) return null
    return Buffer.from(bytes).toString('utf8')
  }

  readBytes(path: string): Uint8Array | null {
    return this.entries.get(path) ?? null
  }

  /**
   * Read a part's relationships file. partPath e.g. 'ppt/slides/slide1.xml' →
   * 'ppt/slides/_rels/slide1.xml.rels'.
   */
  readRels(partPath: string): Map<string, Relationship> {
    const bytes = this.entries.get(relsPathFor(partPath))
    if (!bytes || bytes.byteLength === 0) return new Map()
    // a fresh copy each call: callers may change what they get
    let parsed = relsByBytes.get(bytes)
    if (!parsed) {
      parsed = parseRels(Buffer.from(bytes).toString('utf8'))
      relsByBytes.set(bytes, parsed)
    }
    return new Map(Array.from(parsed, ([id, rel]) => [id, { ...rel }]))
  }

  /**
   * Read the presentation's slide size and the slide part paths in order.
   */
  readPresentation(): { size: SlideSize; slidePaths: string[] } {
    const presBytes = this.entries.get('ppt/presentation.xml')
    const relsBytes = this.entries.get(relsPathFor('ppt/presentation.xml'))
    const cached = this.presentationRead
    if (!cached || cached.presBytes !== presBytes || cached.relsBytes !== relsBytes) {
      this.presentationRead = { presBytes, relsBytes, value: this.parsePresentation() }
    }
    const { size, slidePaths } = this.presentationRead!.value
    return { size: { ...size }, slidePaths: [...slidePaths] }
  }

  /** what readPresentation last read, with the entries it read it from */
  private presentationRead?: {
    presBytes: Uint8Array | undefined
    relsBytes: Uint8Array | undefined
    value: { size: SlideSize; slidePaths: string[] }
  }

  private parsePresentation(): { size: SlideSize; slidePaths: string[] } {
    const presXml = this.readText('ppt/presentation.xml')
    if (!presXml) throw new Error('pptx: missing ppt/presentation.xml')

    const parser = new XMLParser({
      ignoreAttributes: false,
      attributeNamePrefix: '@_',
      isArray: (name) => name === 'p:sldId',
    })
    const pres = asXmlNode(parser.parse(presXml))
    const rootRaw = pres['p:presentation'] ?? pres.presentation
    if (!rootRaw) throw new Error('pptx: malformed presentation.xml')
    const root = asXmlNode(rootRaw)

    // Slide size
    const szRaw = root['p:sldSz'] ?? root.sldSz
    const sz = szRaw ? asXmlNode(szRaw) : null
    const emuOr = (raw: unknown, fallback: number): number => {
      // A corrupt presentation.xml may carry a missing or non-numeric sldSz;
      // without this guard parseInt yields NaN and poisons every layout.
      const parsed = parseInt(String(raw), 10)
      return Number.isFinite(parsed) && parsed > 0 ? parsed : fallback
    }
    const size: SlideSize = {
      cx: sz ? emuOr(sz['@_cx'], 9144000) : 9144000,
      cy: sz ? emuOr(sz['@_cy'], 6858000) : 6858000,
    }

    // Slide order: presentation.xml.rels maps r:id to slide parts
    const rels = this.readRels('ppt/presentation.xml')
    const sldIdLst = asXmlNode(root['p:sldIdLst'] ?? root.sldIdLst)
    const slidePaths: string[] = []
    for (const id of xmlArray(sldIdLst['p:sldId'])) {
      const rId = id['@_r:id'] ?? id['@_id']
      if (!rId) continue
      const rel = rels.get(String(rId))
      if (!rel) continue
      slidePaths.push(resolveTarget('ppt/presentation.xml', rel.target))
    }
    return { size, slidePaths }
  }

  /** Resolve a slide's layout / master part paths (via the rels chain). */
  resolveSlideChain(slidePath: string): {
    layoutPath?: string
    masterPath?: string
    themePath?: string
  } {
    const slideRels = this.readRels(slidePath)
    let layoutPath: string | undefined
    for (const rel of slideRels.values()) {
      if (rel.type.endsWith('/slideLayout')) {
        layoutPath = resolveTarget(slidePath, rel.target)
        break
      }
    }
    // Damaged decks ship slides without a rels part (or without the mandatory slideLayout
    // relationship). PowerPoint refuses such files; LibreOffice renders them on the first
    // layout of the first master, which keeps the deck's background/decorations — do the same.
    if (!layoutPath) layoutPath = this.fallbackLayoutPath(slidePath)
    let masterPath: string | undefined
    let themePath: string | undefined
    if (layoutPath) {
      const layoutRels = this.readRels(layoutPath)
      for (const rel of layoutRels.values()) {
        if (rel.type.endsWith('/slideMaster')) {
          masterPath = resolveTarget(layoutPath, rel.target)
          break
        }
      }
    }
    if (masterPath) {
      const masterRels = this.readRels(masterPath)
      for (const rel of masterRels.values()) {
        if (rel.type.endsWith('/theme')) {
          themePath = resolveTarget(masterPath, rel.target)
          break
        }
      }
    }
    return { layoutPath, masterPath, themePath }
  }

  /**
   * Layout for a slide that lost its slideLayout relationship: the first master's layouts in
   * sldLayoutIdLst order, preferring the title layout for a slide carrying a ctrTitle placeholder
   * (what the deck's own title page would have referenced), else the first layout.
   */
  private fallbackLayoutPath(slidePath: string): string | undefined {
    const presXml = this.readText('ppt/presentation.xml')
    if (!presXml) return undefined
    const presRels = this.readRels('ppt/presentation.xml')
    const masterRid = /<p:sldMasterId\b[^>]*\br:id="([^"]+)"/.exec(presXml)?.[1]
    const masterRel = masterRid
      ? presRels.get(masterRid)
      : [...presRels.values()].find((r) => r.type.endsWith('/slideMaster'))
    if (!masterRel) return undefined
    const masterPath = resolveTarget('ppt/presentation.xml', masterRel.target)
    const masterXml = this.readText(masterPath)
    if (!masterXml) return undefined
    const masterRels = this.readRels(masterPath)
    const layouts: string[] = []
    for (const m of masterXml.matchAll(/<p:sldLayoutId\b[^>]*\br:id="([^"]+)"/g)) {
      const rel = masterRels.get(m[1]!)
      if (rel) layouts.push(resolveTarget(masterPath, rel.target))
    }
    if (!layouts.length)
      for (const rel of masterRels.values())
        if (rel.type.endsWith('/slideLayout')) layouts.push(resolveTarget(masterPath, rel.target))
    if (!layouts.length) return undefined
    const wantsTitle = /<p:ph\b[^>]*\btype="ctrTitle"/.test(this.readText(slidePath) ?? '')
    if (wantsTitle) {
      const title = layouts.find((p) =>
        /<p:sldLayout\b[^>]*\btype="title"/.test(this.readText(p) ?? ''),
      )
      if (title) return title
    }
    return layouts[0]
  }
}

function isXmlPart(name: string): boolean {
  return /\.(xml|rels)$/i.test(name)
}

/** Only re-encodes when a prefix actually changed, so untouched parts stay byte-identical. */
function canonicalXmlBytes(bytes: Uint8Array): Uint8Array {
  const text = Buffer.from(bytes).toString('utf8')
  const fixed = canonicalizeNsPrefixes(text)
  return fixed === text ? bytes : new Uint8Array(Buffer.from(fixed, 'utf8'))
}

/** 'ppt/slides/slide1.xml' → 'ppt/slides/_rels/slide1.xml.rels' */
export function relsPathFor(partPath: string): string {
  const idx = partPath.lastIndexOf('/')
  const dir = idx >= 0 ? partPath.slice(0, idx) : ''
  const file = idx >= 0 ? partPath.slice(idx + 1) : partPath
  return `${dir ? dir + '/' : ''}_rels/${file}.rels`
}

/**
 * Resolve a relative target into an absolute path inside the zip.
 * basePart is the referencing part's path (its directory is the base); target may be
 * something like '../slideLayouts/slideLayout1.xml'.
 */
export function resolveTarget(basePart: string, target: string): string {
  if (/^[A-Za-z][A-Za-z0-9+.-]*:/.test(target)) return ''
  let decoded: string
  try {
    decoded = decodeURIComponent(target)
  } catch {
    return ''
  }
  const baseSlash = basePart.lastIndexOf('/')
  // Test the root anchor after normalizing: a backslash-led target is rooted too.
  const normalized = decoded.replace(/\\/g, '/')
  const parts = normalized.startsWith('/')
    ? []
    : (baseSlash >= 0 ? basePart.slice(0, baseSlash) : '').split('/').filter(Boolean)
  for (const seg of normalized.split('/')) {
    if (seg === '.' || seg === '') continue
    if (seg === '..') parts.pop()
    else parts.push(seg)
  }
  return parts.join('/')
}
