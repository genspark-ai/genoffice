/**
 * The picture run of a paragraph that holds one in-line picture (Word's In
 * Line with Text): its exact <w:drawing> element and the run's <w:rPr>. A
 * picture paragraph dragged into a line of text becomes that run there (Word
 * moves the picture like a character and leaves the paragraph mark behind),
 * and the drawing saves verbatim, its relationship id still valid in the same
 * part. Null when the paragraph holds no such run: a floating drawing, a
 * drawing inside mc:AlternateContent (its fallback would be lost), or more than
 * one drawing.
 */
export interface InlineDrawingRun {
  xml: string
  rawRPr: string | null
}

export function inlineDrawingRun(paragraphXml: string): InlineDrawingRun | null {
  const drawings = paragraphXml.match(/<w:drawing\b/g)
  if (!drawings || drawings.length !== 1) return null
  if (/<mc:AlternateContent\b/.test(paragraphXml) || /<w:pict\b/.test(paragraphXml)) return null
  const start = paragraphXml.indexOf('<w:drawing')
  const close = paragraphXml.indexOf('</w:drawing>', start)
  if (close < 0) return null
  const xml = paragraphXml.slice(start, close + '</w:drawing>'.length)
  if (!/<wp:inline\b/.test(xml)) return null
  // the run that holds it: the last run opened before the drawing
  const before = paragraphXml.slice(0, start)
  const runOpen = Math.max(before.lastIndexOf('<w:r>'), before.lastIndexOf('<w:r '))
  if (runOpen < 0) return null
  const runHead = before.slice(runOpen)
  const rPr = /<w:rPr>[\s\S]*?<\/w:rPr>|<w:rPr\/>/.exec(runHead)
  return { xml, rawRPr: rPr ? rPr[0] : null }
}
