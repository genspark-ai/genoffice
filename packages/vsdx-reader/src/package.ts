import JSZip from 'jszip'
import { assertZipInflatesWithinLimits } from '@genoffice/zip-gate'
import { VsdxError } from './errors'
import type { VsdxLimits } from './types'
import { childrenNamed, parseXml, type XmlNode } from './xml'

export interface Relationship {
  id: string
  type: string
  target: string
}

const OLE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0]

export function resolveTarget(basePart: string, target: string): string {
  if (/^[A-Za-z][A-Za-z0-9+.-]*:/.test(target)) return ''
  let decoded: string
  try {
    decoded = decodeURIComponent(target)
  } catch {
    return ''
  }
  const normalized = decoded.replace(/\\/g, '/')
  const slash = basePart.lastIndexOf('/')
  const segments = normalized.startsWith('/')
    ? []
    : (slash >= 0 ? basePart.slice(0, slash) : '').split('/').filter(Boolean)
  for (const segment of normalized.split('/')) {
    if (segment === '.' || segment === '') continue
    if (segment === '..') segments.pop()
    else segments.push(segment)
  }
  return segments.join('/')
}

function relsPathFor(part: string): string {
  const slash = part.lastIndexOf('/')
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`
}

// OPC part names compare case-insensitively.
const key = (path: string): string => path.replace(/^\/+/, '').toLowerCase()

export class VsdxPackage {
  private readonly xmlCache = new Map<string, XmlNode | null>()
  private readonly relsCache = new Map<string, Relationship[]>()

  private constructor(
    private readonly files: Map<string, JSZip.JSZipObject>,
    private readonly limits: VsdxLimits,
  ) {}

  static async open(bytes: Uint8Array, limits: VsdxLimits): Promise<VsdxPackage> {
    if (bytes.length >= 4 && OLE_MAGIC.every((byte, i) => bytes[i] === byte)) {
      throw new VsdxError(
        'legacy-binary',
        'This is a binary Visio drawing (.vsd) or a password-protected file; only .vsdx can be opened',
      )
    }
    if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      throw new VsdxError('not-a-zip', 'The file is not a Visio .vsdx drawing')
    }
    try {
      await assertZipInflatesWithinLimits(bytes, {
        maxParts: limits.maxZipParts,
        maxPartBytes: limits.maxZipPartBytes,
        maxTotalBytes: limits.maxZipTotalBytes,
      })
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : String(cause)
      throw message.startsWith('zip rejected:')
        ? new VsdxError('zip-rejected', `The drawing was rejected: ${message}`, { cause })
        : new VsdxError('not-a-zip', `The file is not a readable .vsdx archive: ${message}`, {
            cause,
          })
    }
    let zip: JSZip
    try {
      zip = await JSZip.loadAsync(bytes)
    } catch (cause) {
      throw new VsdxError('not-a-zip', 'The file is not a readable .vsdx archive', { cause })
    }
    const files = new Map<string, JSZip.JSZipObject>()
    for (const file of Object.values(zip.files)) {
      if (!file.dir && !files.has(key(file.name))) files.set(key(file.name), file)
    }
    return new VsdxPackage(files, limits)
  }

  has(path: string): boolean {
    return this.files.has(key(path))
  }

  async bytes(path: string): Promise<Uint8Array | null> {
    const file = this.files.get(key(path))
    return file ? file.async('uint8array') : null
  }

  async xml(path: string): Promise<XmlNode | null> {
    const cached = this.xmlCache.get(key(path))
    if (cached !== undefined) return cached
    const bytes = await this.bytes(path)
    let node: XmlNode | null = null
    if (bytes) {
      if (bytes.length > this.limits.maxXmlBytes) {
        throw new VsdxError(
          'zip-rejected',
          `${path} is ${bytes.length} bytes, over the ${this.limits.maxXmlBytes} limit`,
        )
      }
      node = parseXml(bytes, path)
    }
    this.xmlCache.set(key(path), node)
    return node
  }

  async rels(part: string): Promise<Relationship[]> {
    const cached = this.relsCache.get(key(part))
    if (cached) return cached
    const out: Relationship[] = []
    const root = await this.xml(part === '' ? '_rels/.rels' : relsPathFor(part))
    for (const rel of childrenNamed(root ?? undefined, 'Relationship')) {
      if ((rel.attrs.TargetMode ?? '').toLowerCase() === 'external') continue
      const target = resolveTarget(part, rel.attrs.Target ?? '')
      if (target === '') continue
      out.push({ id: rel.attrs.Id ?? '', type: rel.attrs.Type ?? '', target })
    }
    this.relsCache.set(key(part), out)
    return out
  }
}
