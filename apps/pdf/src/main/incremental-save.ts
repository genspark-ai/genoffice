import { appendFile, chmod, stat } from 'node:fs/promises'
import {
  PDFArray,
  PDFBool,
  PDFContext,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNull,
  PDFNumber,
  PDFObject,
  PDFRawStream,
  PDFRef,
  PDFString,
} from 'pdf-lib'
import { atomicWriteVia } from '@genoffice/electron-utils/atomic-write'
import { copyFileExclusive } from '@genoffice/electron-utils/copy-file'
import type { FileBackedDocument } from './file-backed-document'
import { PdfFileReader, UnsupportedPdfStructure } from './pdf-file-reader'

const CONTENTS = PDFName.of('Contents')
const RESOURCES = PDFName.of('Resources')
const LENGTH = PDFName.of('Length')
const PARENT = PDFName.of('Parent')

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && Buffer.compare(a, b) === 0

/** /Resources of a page as the file gives it: the page's own, else the nearest ancestor's */
function inheritedResources(reader: PdfFileReader, page: PDFDict): PDFObject | undefined {
  let node: PDFObject | undefined = page
  for (let depth = 0; node instanceof PDFDict && depth < 64; depth++) {
    const own = node.get(RESOURCES)
    if (own) return own
    node = reader.resolve(node.get(PARENT))
  }
  return undefined
}

/**
 * Write `edited` — a document holding re-authored copies of the pages at
 * `pageIndices` of the source, in that order — back as an incremental update:
 * the source bytes are copied untouched and the changed pages' content and
 * resources are appended after them with a cross-reference section that chains
 * to the previous one. Nothing of the source is loaded beyond the objects
 * those pages reference, so the cost does not grow with the file.
 *
 * Each page keeps its object number and every entry of its dictionary other
 * than /Contents and /Resources: its annotations, links to other pages,
 * bookmarks that point at it and its place in the page tree all still hold.
 * An object the edit left as it was (a font, an image) is referenced where it
 * already is instead of being written a second time.
 *
 * Throws UnsupportedPdfStructure, before anything is written, for a source
 * this cannot extend (encrypted, or cross-reference data that needs repair).
 */
export async function appendPageContentUpdate(options: {
  sourcePath: string
  targetPath: string
  edited: Uint8Array
  pageIndices: readonly number[]
  /** Last check on the complete file, before it replaces the target; a throw leaves the target as it was */
  verify?: (writtenPath: string) => Promise<void>
}): Promise<void> {
  const { sourcePath, targetPath, pageIndices } = options
  const reader = new PdfFileReader(sourcePath)
  let update: Buffer
  let sourceSize: number
  let pageRefs: PDFRef[]
  try {
    const edited = await PDFDocument.load(options.edited, { updateMetadata: false })
    const editedPages = edited.getPages()
    if (editedPages.length !== pageIndices.length) {
      throw new Error(
        `incremental save: ${editedPages.length} edited pages for ${pageIndices.length} page indices`,
      )
    }
    const out = PDFContext.create()
    let nextNumber = reader.size
    /** edited-document object number → where it lives in the output */
    const placed = new Map<number, PDFRef>()
    const written: { ref: PDFRef; object: PDFObject }[] = []
    const equalMemo = new Map<string, boolean>()
    const comparing = new Set<string>()

    const equal = (original: PDFObject | undefined, copy: PDFObject | undefined): boolean => {
      if (original instanceof PDFRef && copy instanceof PDFRef) {
        const key = `${original.objectNumber}:${copy.objectNumber}`
        const known = equalMemo.get(key)
        if (known !== undefined) return known
        // a cycle is not followed: its objects are written again, which is always correct
        if (comparing.has(key)) return false
        comparing.add(key)
        const result = equal(reader.object(original), edited.context.lookup(copy))
        comparing.delete(key)
        equalMemo.set(key, result)
        return result
      }
      const a = original instanceof PDFRef ? reader.object(original) : original
      const b = copy instanceof PDFRef ? edited.context.lookup(copy) : copy
      const aNull = a === undefined || a === PDFNull
      const bNull = b === undefined || b === PDFNull
      if (aNull || bNull) return aNull && bNull
      if (a instanceof PDFRawStream && b instanceof PDFRawStream) {
        return equalDicts(a.dict, b.dict, true) && sameBytes(a.contents, b.contents)
      }
      if (a instanceof PDFDict && b instanceof PDFDict) return equalDicts(a, b, false)
      if (a instanceof PDFArray && b instanceof PDFArray) {
        if (a.size() !== b.size()) return false
        for (let i = 0; i < a.size(); i++) if (!equal(a.get(i), b.get(i))) return false
        return true
      }
      if (a instanceof PDFNumber && b instanceof PDFNumber) return a.asNumber() === b.asNumber()
      if (a instanceof PDFBool && b instanceof PDFBool) return a.asBoolean() === b.asBoolean()
      const aText = a instanceof PDFString || a instanceof PDFHexString
      const bText = b instanceof PDFString || b instanceof PDFHexString
      if (aText && bText) return sameBytes(a.asBytes(), b.asBytes())
      return a.constructor === b.constructor && a.toString() === b.toString()
    }
    const equalDicts = (a: PDFDict, b: PDFDict, stream: boolean): boolean => {
      const keys = (d: PDFDict) => d.keys().filter((k) => !(stream && k === LENGTH))
      const aKeys = keys(a)
      if (aKeys.length !== keys(b).length) return false
      return aKeys.every((k) => b.has(k) && equal(a.get(k), b.get(k)))
    }

    /** `value` from the edited document, in the output's numbering. `peer` is what the
        source has in the same place and `siblings` the dictionary it sits in: the engine
        renames resources when it regenerates a page, so an unchanged font or image is
        looked for under any name there. A match is referenced where it already is. */
    const place = (
      value: PDFObject,
      peer: PDFObject | undefined,
      siblings?: PDFDict,
    ): PDFObject => {
      if (!(value instanceof PDFRef)) return placeDirect(value, reader.resolve(peer))
      const known = placed.get(value.objectNumber)
      if (known) return known
      const candidates = [peer, ...(siblings?.values() ?? [])]
      const existing = candidates.find(
        (candidate): candidate is PDFRef => candidate instanceof PDFRef && equal(candidate, value),
      )
      if (existing) {
        placed.set(value.objectNumber, existing)
        return existing
      }
      const target = edited.context.lookup(value)
      if (target === undefined) return PDFNull
      const ref = PDFRef.of(nextNumber++)
      placed.set(value.objectNumber, ref)
      written.push({ ref, object: placeDirect(target, reader.resolve(peer)) })
      return ref
    }
    const placeDirect = (value: PDFObject, peer: PDFObject | undefined): PDFObject => {
      if (value instanceof PDFRawStream) {
        const peerDict = peer instanceof PDFRawStream ? peer.dict : undefined
        const dict = placeDict(value.dict, peerDict)
        dict.set(LENGTH, PDFNumber.of(value.contents.length))
        return PDFRawStream.of(dict, value.contents)
      }
      if (value instanceof PDFDict)
        return placeDict(value, peer instanceof PDFDict ? peer : undefined)
      if (value instanceof PDFArray) {
        const array = PDFArray.withContext(out)
        const peers = peer instanceof PDFArray ? peer : undefined
        for (let i = 0; i < value.size(); i++) array.push(place(value.get(i), peers?.get(i)))
        return array
      }
      return value
    }
    const placeDict = (value: PDFDict, peer: PDFDict | undefined): PDFDict => {
      const dict = PDFDict.withContext(out)
      for (const [key, entry] of value.entries()) dict.set(key, place(entry, peer?.get(key), peer))
      return dict
    }

    pageRefs = pageIndices.map((pageIndex) => reader.pageRef(pageIndex))
    const pages: { ref: PDFRef; object: PDFDict }[] = []
    editedPages.forEach((editedPage, i) => {
      const ref = pageRefs[i]!
      const original = reader.object(ref)
      if (!(original instanceof PDFDict)) {
        throw new UnsupportedPdfStructure(`page ${pageIndices[i]! + 1} is not a dictionary`)
      }
      const page = PDFDict.withContext(out)
      for (const [key, entry] of original.entries()) page.set(key, entry)
      const contents = editedPage.node.get(CONTENTS)
      if (contents) page.set(CONTENTS, place(contents, original.get(CONTENTS)))
      else page.delete(CONTENTS)
      const resources = editedPage.node.getInheritableAttribute(RESOURCES)
      if (resources) page.set(RESOURCES, place(resources, inheritedResources(reader, original)))
      pages.push({ ref, object: page })
    })

    sourceSize = reader.fileSize
    update = serializeUpdate(reader, [...written, ...pages], nextNumber, (key) =>
      reader.trailer.get(PDFName.of(key)),
    )
  } finally {
    reader.close()
  }

  await writeBehindSource(sourcePath, targetPath, sourceSize, update, async (temp) => {
    const check = new PdfFileReader(temp)
    try {
      pageIndices.forEach((pageIndex, i) => {
        const ref = check.pageRef(pageIndex)
        if (
          ref.objectNumber !== pageRefs[i]!.objectNumber ||
          !(check.object(ref) instanceof PDFDict)
        ) {
          throw new Error(`incremental save: page ${pageIndex + 1} does not read back`)
        }
      })
    } finally {
      check.close()
    }
    await options.verify?.(temp)
  })
}

/**
 * Write the objects a file-backed document changed as an incremental update
 * behind the untouched source bytes. `expectedPages` is what the result must
 * read back as, checked before it replaces the target.
 */
export async function appendDocumentUpdate(options: {
  sourcePath: string
  targetPath: string
  document: FileBackedDocument
  expectedPages: number
}): Promise<void> {
  const { sourcePath, targetPath, document, expectedPages } = options
  const { reader } = document
  const objects = document.changes()
  const context = document.doc.context
  const update =
    objects.length === 0
      ? Buffer.alloc(0)
      : serializeUpdate(
          reader,
          objects,
          Math.max(reader.size, context.largestObjectNumber + 1),
          (key) => context.trailerInfo[key],
        )
  await writeBehindSource(sourcePath, targetPath, reader.fileSize, update, async (temp) => {
    const check = new PdfFileReader(temp)
    try {
      const pages = check.pageRefs()
      if (pages.length !== expectedPages) {
        throw new Error(
          `incremental save: ${pages.length} pages read back, expected ${expectedPages}`,
        )
      }
      for (const ref of pages) {
        if (!(check.object(ref) instanceof PDFDict)) {
          throw new Error(`incremental save: page object ${ref.objectNumber} does not read back`)
        }
      }
      for (const { ref } of objects) {
        if (check.object(ref) === undefined) {
          throw new Error(`incremental save: object ${ref.objectNumber} does not read back`)
        }
      }
    } finally {
      check.close()
    }
  })
}

async function writeBehindSource(
  sourcePath: string,
  targetPath: string,
  sourceSize: number,
  update: Buffer,
  check: (writtenPath: string) => Promise<void>,
): Promise<void> {
  await atomicWriteVia(targetPath, async (temp) => {
    await copyFileExclusive(sourcePath, temp)
    const copied = await stat(temp)
    // the offsets in the update are only right behind exactly the bytes that were read
    if (copied.size !== sourceSize) {
      throw new Error('incremental save: the source file changed while it was being saved')
    }
    // the copy takes the mode of a read-only source and would refuse the update
    if (update.length > 0 && !(copied.mode & 0o200)) await chmod(temp, copied.mode | 0o200)
    if (update.length > 0) await appendFile(temp, update)
    await check(temp)
  })
}

function objectBytes(object: PDFObject): Uint8Array {
  const bytes = new Uint8Array(object.sizeInBytes())
  object.copyBytesInto(bytes, 0)
  return bytes
}

/** The appended part of the file: the objects, then a cross-reference section of
    the same kind as the source's newest one, chained to it through /Prev */
function serializeUpdate(
  reader: PdfFileReader,
  objects: { ref: PDFRef; object: PDFObject }[],
  nextNumber: number,
  trailerEntry: (key: 'Root' | 'Info' | 'ID') => PDFObject | undefined,
): Buffer {
  const parts: Uint8Array[] = []
  let position = reader.fileSize
  const push = (part: Uint8Array | string): void => {
    const bytes = typeof part === 'string' ? Buffer.from(part, 'latin1') : part
    parts.push(bytes)
    position += bytes.length
  }
  const entries: { number: number; generation: number; offset: number }[] = []
  // the source may end without a line break after its %%EOF
  push('\n')
  for (const { ref, object } of objects) {
    entries.push({ number: ref.objectNumber, generation: ref.generationNumber, offset: position })
    push(`${ref.objectNumber} ${ref.generationNumber} obj\n`)
    push(objectBytes(object))
    push('\nendobj\n')
  }
  const carried = (['Root', 'Info', 'ID'] as const)
    .map((key) => {
      const value = trailerEntry(key)
      return value ? ` /${key} ${value.toString()}` : ''
    })
    .join('')
  let size = nextNumber
  const runs = (list: typeof entries): (typeof entries)[] => {
    const sorted = [...list].sort((a, b) => a.number - b.number)
    const out: (typeof entries)[] = []
    for (const entry of sorted) {
      const last = out[out.length - 1]
      if (last && last[last.length - 1]!.number + 1 === entry.number) last.push(entry)
      else out.push([entry])
    }
    return out
  }
  const xrefOffset = position
  if (reader.newestSectionIsStream) {
    const streamNumber = size++
    entries.push({ number: streamNumber, generation: 0, offset: xrefOffset })
    const offsetWidth = Math.max(4, Math.ceil(Math.log2(xrefOffset + 1) / 8))
    const rowLength = 1 + offsetWidth + 2
    const sections = runs(entries)
    const rows = Buffer.alloc(entries.length * rowLength)
    let row = 0
    for (const entry of sections.flat()) {
      const at = row++ * rowLength
      rows[at] = 1
      let offset = entry.offset
      for (let i = offsetWidth; i >= 1; i--) {
        rows[at + i] = offset % 256
        offset = Math.floor(offset / 256)
      }
      rows.writeUInt16BE(entry.generation, at + 1 + offsetWidth)
    }
    const index = sections.map((run) => `${run[0]!.number} ${run.length}`).join(' ')
    push(
      `${streamNumber} 0 obj\n<< /Type /XRef /Size ${size} /Index [${index}] /W [1 ${offsetWidth} 2]` +
        `${carried} /Prev ${reader.startXref} /Length ${rows.length} >>\nstream\n`,
    )
    push(rows)
    push('\nendstream\nendobj\n')
  } else {
    push('xref\n')
    for (const run of runs(entries)) {
      push(`${run[0]!.number} ${run.length}\n`)
      for (const entry of run) {
        push(
          `${String(entry.offset).padStart(10, '0')} ${String(entry.generation).padStart(5, '0')} n \n`,
        )
      }
    }
    push(`trailer\n<< /Size ${size}${carried} /Prev ${reader.startXref} >>\n`)
  }
  push(`startxref\n${xrefOffset}\n%%EOF\n`)
  return Buffer.concat(parts)
}
