/**
 * The file an embedded object of an Office document holds, in the forms Office
 * stores one: a 2007-format file as a part of its own, a 97-2003 file as the
 * compound file it already is, a PDF in Acrobat's object, and any other file
 * in a Package object.
 */
import { hasOle2Signature, openOle2Container } from './index'
import { readPackageObject } from './package-object'

export interface EmbeddedFile {
  /** a safe name of its own for the copy, no folder */
  fileName: string
  data: Uint8Array
  /** out of a Package object: a file of any type, under the name it came with */
  packaged: boolean
}

const OOXML_NAMES: Record<string, string> = {
  docx: 'Document',
  docm: 'Document',
  dotx: 'Document',
  xlsx: 'Worksheet',
  xlsm: 'Worksheet',
  xlsb: 'Worksheet',
  xltx: 'Worksheet',
  pptx: 'Presentation',
  pptm: 'Presentation',
  ppsx: 'Presentation',
  potx: 'Presentation',
}

/** the stream that makes a compound file a document, and the progIds Office gives its object */
const LEGACY_KINDS = [
  {
    ext: 'doc',
    streams: ['WordDocument'],
    progId: /^Word\.(Document|Template)\b/i,
    name: 'Document',
  },
  {
    ext: 'xls',
    streams: ['Workbook', 'Book'],
    progId: /^(Excel\.(Sheet|Chart)\b|Worksheet$)/i,
    name: 'Worksheet',
  },
  {
    ext: 'ppt',
    streams: ['PowerPoint Document'],
    progId: /^PowerPoint\.(Show|Slide)\b/i,
    name: 'Presentation',
  },
] as const

const isZip = (bytes: Uint8Array): boolean =>
  bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4

const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46, 0x2d]

/**
 * A name a file from inside a document may be written under: the last path
 * component, without what a file system reads as structure or drops (a
 * trailing dot would hide the extension Windows runs it by). Null when nothing
 * usable is left or the name is a hidden file's.
 */
export function embeddedFileName(name: string): string | null {
  const base = (name.split(/[\\/]/).pop() ?? '')
    // eslint-disable-next-line no-control-regex -- a file name out of a document must not carry controls
    .replace(/[\u0000-\u001f\u007f<>:"|?*]/g, '_')
    // direction marks make a name read as another extension than it has
    .replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069]/g, '')
    .trimStart()
    .slice(0, 200)
    // after the cut: a name cut back to "x.exe." must lose that dot too
    .replace(/[.\s]+$/, '')
  return base && !base.startsWith('.') ? base : null
}

/**
 * The file in the part `partName` of an object with `progId`; null when the
 * part is not a file this reads (an equation, a chart of another application,
 * a picture kept in its application's own format).
 */
export function readEmbeddedFile(
  partName: string,
  progId: string,
  bytes: Uint8Array,
  maxBytes: number,
): EmbeddedFile | null {
  if (bytes.length > maxBytes) return null
  const ext = /\.([a-z0-9]+)$/i.exec(partName)?.[1]?.toLowerCase() ?? ''
  if (isZip(bytes)) {
    const name = OOXML_NAMES[ext]
    return name ? { fileName: `${name}.${ext}`, data: bytes, packaged: false } : null
  }
  if (!hasOle2Signature(bytes)) return null
  if (/^Package/i.test(progId)) {
    const packed = readPackageObject(bytes, maxBytes)
    const fileName = packed && embeddedFileName(packed.fileName)
    return packed && fileName ? { fileName, data: packed.data, packaged: true } : null
  }
  const opened = openOle2Container(bytes, { maxBytes, maxStreamBytes: maxBytes })
  if (!opened.ok) return null
  const { container } = opened
  const contents = container.stream('CONTENTS')
  if (contents && PDF_MAGIC.every((byte, at) => contents[at] === byte)) {
    return { fileName: 'Document.pdf', data: contents, packaged: false }
  }
  for (const kind of LEGACY_KINDS) {
    if (!kind.streams.some((stream) => container.stream(stream))) continue
    // the stream alone is not enough: a Graph chart keeps its data in a Workbook stream too
    if (ext !== kind.ext && !kind.progId.test(progId)) continue
    return { fileName: `${kind.name}.${kind.ext}`, data: bytes, packaged: false }
  }
  return null
}
