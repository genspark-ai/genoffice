import { constants, inflateSync } from 'node:zlib'
import { PDFArray, PDFDict, PDFName, PDFRef } from 'pdf-lib'
import type { PDFObject } from 'pdf-lib'
import { PdfFileReader } from './pdf-file-reader'
import { shownTextBytes } from './shown-text'

/** a page showing fewer non-blank string bytes than this may hold under a line
    of text (two-byte codes); the viewer then reads its text to decide */
const TEXT_BYTES = 64
/** text mostly starts early in a page's content, so little is read at first; a
    page still without text after the larger read is left for the viewer to judge */
const CONTENT_READS = [16 * 1024, 1024 * 1024]

function inherited(reader: PdfFileReader, page: PDFDict, key: PDFName): PDFObject | undefined {
  let node: PDFObject | undefined = page
  for (let depth = 0; node instanceof PDFDict && depth < 64; depth++) {
    const own = node.get(key)
    if (own) return reader.resolve(own)
    node = reader.resolve(node.get(PDFName.of('Parent')))
  }
  return undefined
}

function streamShownBytes(reader: PdfFileReader, ref: PDFRef, limit: number): number {
  const stream = reader.streamStart(ref, limit)
  if (!stream) return 0
  const filter = reader.resolve(stream.dict.get(PDFName.of('Filter')))
  const only = filter instanceof PDFArray && filter.size() === 1 ? filter.get(0) : filter
  if (only === undefined) return shownTextBytes(stream.contents, TEXT_BYTES)
  if (only !== PDFName.of('FlateDecode')) return 0
  try {
    // a cut-off stream still yields what its start decodes to
    const decoded = inflateSync(stream.contents, { finishFlush: constants.Z_SYNC_FLUSH })
    return shownTextBytes(decoded, TEXT_BYTES)
  } catch {
    return 0
  }
}

/** Whether the page's own content shows at least TEXT_BYTES of text. Text drawn
    by a form XObject is not counted: such a page stays a candidate. */
function showsText(reader: PdfFileReader, page: PDFDict): boolean {
  const contents = page.get(PDFName.of('Contents'))
  const first = contents instanceof PDFRef ? reader.head(contents) : contents
  const streams = (first instanceof PDFArray ? first.asArray() : [contents]).filter(
    (stream): stream is PDFRef => stream instanceof PDFRef,
  )
  for (const limit of CONTENT_READS) {
    let shown = 0
    for (const ref of streams) {
      shown += streamShownBytes(reader, ref, limit)
      if (shown >= TEXT_BYTES) return true
    }
  }
  return false
}

export interface PageSurvey {
  /** Pages that may hold next to no text: no font resources, or content that
      shows under a line of it */
  sparse: number[]
  widgets: number[]
}

const CACHED_OBJECTS = 20_000
/** the survey runs in the main process: it gives the event loop a turn this often */
const SLICE_MS = 12

/** Only a sparse page can be a scan and only a page with a widget adds to the
    form; null when the structure cannot be read, and the caller checks every page */
export async function surveyPages(path: string): Promise<PageSurvey | null> {
  let reader: PdfFileReader
  try {
    reader = new PdfFileReader(path)
  } catch {
    return null
  }
  try {
    const survey: PageSurvey = { sparse: [], widgets: [] }
    let sliceStart = performance.now()
    let pageIndex = -1
    for (const ref of reader.pages()) {
      pageIndex += 1
      if (performance.now() - sliceStart > SLICE_MS) {
        await new Promise((resolve) => setImmediate(resolve))
        sliceStart = performance.now()
      }
      const page = reader.object(ref)
      if (!(page instanceof PDFDict)) continue
      const resources = inherited(reader, page, PDFName.of('Resources'))
      const fonts =
        resources instanceof PDFDict ? reader.resolve(resources.get(PDFName.of('Font'))) : undefined
      const hasFonts = fonts instanceof PDFDict && fonts.keys().length > 0
      if (!hasFonts || !showsText(reader, page)) survey.sparse.push(pageIndex)
      const annots = reader.resolve(page.get(PDFName.of('Annots')))
      const isWidget = (annot: PDFObject): boolean => {
        const dict = reader.resolve(annot)
        return (
          dict instanceof PDFDict &&
          reader.resolve(dict.get(PDFName.of('Subtype'))) === PDFName.of('Widget')
        )
      }
      if (annots instanceof PDFArray && annots.asArray().some(isWidget)) {
        survey.widgets.push(pageIndex)
      }
      // a long document has hundreds of thousands of annotations; none is needed twice
      reader.forget(CACHED_OBJECTS)
    }
    return survey
  } catch {
    return null
  } finally {
    reader.close()
  }
}
