import { createHash } from 'node:crypto'
import { PDFContext, PDFDocument, PDFName, PDFObject, PDFRawStream, PDFRef } from 'pdf-lib'
import { PdfFileReader } from './pdf-file-reader'

interface Fingerprint {
  text: string
  data?: Uint8Array
}

function fingerprint(object: PDFObject): Fingerprint {
  const stream = object instanceof PDFRawStream ? object : undefined
  const text = createHash('sha1')
    .update(`${object.constructor.name}\n${(stream?.dict ?? object).toString()}`)
    .digest('base64')
  return stream ? { text, data: stream.contents } : { text }
}

/** The document's objects, each read from the file the first time it is asked for */
class FileObjects extends Map<PDFRef, PDFObject> {
  readonly asRead = new Map<PDFRef, Fingerprint>()
  private readonly removed = new Set<PDFRef>()

  constructor(private readonly reader: PdfFileReader) {
    super()
  }

  override get(ref: PDFRef): PDFObject | undefined {
    const held = super.get(ref)
    if (held || this.removed.has(ref) || ref.objectNumber >= this.reader.size) return held
    const object = this.reader.object(ref)
    if (!object) return undefined
    this.asRead.set(ref, fingerprint(object))
    super.set(ref, object)
    return object
  }

  override has(ref: PDFRef): boolean {
    return this.get(ref) !== undefined
  }

  override delete(ref: PDFRef): boolean {
    const existed = this.get(ref) !== undefined
    this.removed.add(ref)
    super.delete(ref)
    return existed
  }

  override set(ref: PDFRef, object: PDFObject): this {
    this.removed.delete(ref)
    return super.set(ref, object)
  }
}

export interface FileBackedDocument {
  doc: PDFDocument
  reader: PdfFileReader
  /** the objects that are new, or that no longer are what the file holds */
  changes(): { ref: PDFRef; object: PDFObject }[]
  close(): void
}

/**
 * The PDF at `path` as a pdf-lib document that holds only the objects it has
 * been asked for: an edit made through it costs what it touches, not the
 * file, and `changes()` then names exactly what has to be written back.
 * Throws UnsupportedPdfStructure for a file that cannot be read object by
 * object (encrypted, cross-reference data that needs repair).
 */
export function openFileBackedDocument(path: string): FileBackedDocument {
  const context = PDFContext.create()
  const reader = new PdfFileReader(path, context)
  try {
    const objects = new FileObjects(reader)
    // pdf-lib reaches objects only through this map
    Object.assign(context, { indirectObjects: objects })
    context.largestObjectNumber = reader.size - 1
    const entry = (key: string): PDFObject | undefined => reader.trailer.get(PDFName.of(key))
    context.trailerInfo = { Root: entry('Root'), Info: entry('Info'), ID: entry('ID') }
    // the constructor is private only to steer callers to load(), which parses a whole file
    const Document = PDFDocument as unknown as new (
      context: PDFContext,
      ignoreEncryption: boolean,
      updateMetadata: boolean,
    ) => PDFDocument
    const doc = new Document(context, true, false)
    const changes = (): { ref: PDFRef; object: PDFObject }[] =>
      [...objects.entries()]
        .filter(([ref, object]) => {
          const before = objects.asRead.get(ref)
          if (!before) return true
          const now = fingerprint(object)
          return now.text !== before.text || now.data !== before.data
        })
        .map(([ref, object]) => ({ ref, object }))
        .sort((a, b) => a.ref.objectNumber - b.ref.objectNumber)
    return { doc, reader, changes, close: () => reader.close() }
  } catch (error) {
    reader.close()
    throw error
  }
}
