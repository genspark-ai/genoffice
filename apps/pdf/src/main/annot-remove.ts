import { PDFArray, PDFDict, PDFHexString, PDFName, PDFNumber, PDFRef, PDFString } from 'pdf-lib'
import type { PDFDocument } from 'pdf-lib'
import type { AnnotDeleteInput } from '../shared/ipc'

const SUBTYPE_NAME: Record<AnnotDeleteInput['subtype'], string> = {
  highlight: 'Highlight',
  underline: 'Underline',
  squiggly: 'Squiggly',
  strikeout: 'StrikeOut',
  note: 'Text',
  line: 'Line',
  square: 'Square',
  circle: 'Circle',
  polygon: 'Polygon',
  caret: 'Caret',
  ink: 'Ink',
  stamp: 'Stamp',
}

/** same tolerance as the engine-side matcher in annot-delete.ts */
const TOL = 2

function numbers(array: PDFArray | undefined): number[] | null {
  if (!array) return null
  const out: number[] = []
  for (let i = 0; i < array.size(); i++) {
    const value = array.lookupMaybe(i, PDFNumber)
    if (!value) return null
    out.push(value.asNumber())
  }
  return out
}

/** the identity rules of annot-delete.ts, read from the annotation's dictionary */
export function annotDictMatches(annot: PDFDict, d: AnnotDeleteInput): boolean {
  if (annot.lookupMaybe(PDFName.of('Subtype'), PDFName) !== PDFName.of(SUBTYPE_NAME[d.subtype])) {
    return false
  }
  const rect = numbers(annot.lookupMaybe(PDFName.of('Rect'), PDFArray))
  if (rect?.length !== 4) return false
  const left = (r: readonly number[]): number => Math.min(r[0]!, r[2]!)
  const right = (r: readonly number[]): number => Math.max(r[0]!, r[2]!)
  const bottom = (r: readonly number[]): number => Math.min(r[1]!, r[3]!)
  const top = (r: readonly number[]): number => Math.max(r[1]!, r[3]!)
  const near = (a: number, b: number): boolean => Math.abs(a - b) <= TOL
  if (d.quadPoints?.length) {
    const quads = numbers(annot.lookupMaybe(PDFName.of('QuadPoints'), PDFArray))
    if (
      d.quadPoints.some((value) => !Number.isFinite(value)) ||
      d.quadPoints.length % 8 ||
      quads?.length !== d.quadPoints.length ||
      quads.some((value, i) => !near(value, d.quadPoints![i]!))
    ) {
      return false
    }
  } else {
    const anchored = near(left(rect), left(d.rect)) && near(top(rect), top(d.rect))
    const whole = anchored && near(right(rect), right(d.rect)) && near(bottom(rect), bottom(d.rect))
    // a note's rect is resized by the viewer to its icon: only the anchor identifies it
    if (d.subtype === 'note' ? !anchored : !whole) return false
  }
  if (d.contents === undefined) return true
  const contents = annot.lookup(PDFName.of('Contents'))
  const text =
    contents instanceof PDFString || contents instanceof PDFHexString ? contents.decodeText() : ''
  return text === d.contents
}

/**
 * Take saved annotations off their pages. The one with the recorded object
 * number goes when it still is that annotation; otherwise the first on the
 * page with the same identity. An entry that matches nothing is skipped.
 */
export function removeAnnotations(pdfDoc: PDFDocument, deletes: readonly AnnotDeleteInput[]): void {
  const pages = pdfDoc.getPages()
  for (const d of deletes) {
    const annots = pages[d.pageIndex]?.node.lookupMaybe(PDFName.of('Annots'), PDFArray)
    if (!annots) continue
    const matching: number[] = []
    for (let i = 0; i < annots.size(); i++) {
      const entry = annots.get(i)
      const annot = pdfDoc.context.lookupMaybe(entry, PDFDict)
      if (!annot || !annotDictMatches(annot, d)) continue
      if (entry instanceof PDFRef && entry.objectNumber === d.objNum) matching.unshift(i)
      else matching.push(i)
    }
    if (matching.length > 0) annots.remove(matching[0]!)
  }
}
