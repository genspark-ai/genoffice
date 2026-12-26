import type { PictureHyperlink } from '@genoffice/docx-engine'

/**
 * The picture run of a paragraph that holds one in-line picture (Word's In
 * Line with Text): its exact <w:drawing> element and the run's <w:rPr>. A
 * picture paragraph dragged into a line of text becomes that run there (Word
 * moves the picture like a character and leaves the paragraph mark behind),
 * and the drawing saves verbatim, its relationship id still valid in the same
 * part. Null when the paragraph holds no such run: a floating drawing, a
 * drawing inside mc:AlternateContent (its fallback would be lost), more than
 * one drawing, or anything else beside the picture (leading tabs or spaces, a
 * bookmark, a comment range, a field) that the run could not take with it.
 */
export interface InlineDrawingRun {
  xml: string
  rawRPr: string | null
  /** the picture's alternative text and linked file as loaded: an edit of either is not in `xml` */
  alt: string | null
  link: string | null
  /** where the picture leads when followed, as loaded */
  hlink: PictureHyperlink | null
}

export function inlineDrawingRun(
  paragraphXml: string,
  alt: string | null = null,
  link: string | null = null,
  hlink: PictureHyperlink | null = null,
): InlineDrawingRun | null {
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
  const rest = (before + paragraphXml.slice(close + '</w:drawing>'.length))
    .replace(/<w:pPr>[\s\S]*?<\/w:pPr>|<w:pPr\/>/, '')
    .replace(/<w:rPr>[\s\S]*?<\/w:rPr>|<w:rPr\/>/g, '')
  if (!PICTURE_ONLY.test(rest)) return null
  return { xml, rawRPr: rPr ? rPr[0] : null, alt, link, hlink }
}

const PICTURE_ONLY =
  /^<w:p(?:\s[^>]*)?>(?:\s|<w:r(?:\s[^>]*)?>\s*<\/w:r>|<w:r(?:\s[^>]*)?\/>|<w:proofErr\b[^>]*\/>)*<\/w:p>$/

type Fields = Record<string, unknown>

/**
 * The paragraph attributes of the paragraph an in-line picture leaves behind
 * when it moves into a line of text, from the layout its picture paragraph
 * carries (as a picture node's attributes or as the file's picture block). The
 * drop and the save both read it, so the save can tell an untouched left-behind
 * paragraph from one reformatted since.
 */
export function pictureParagraphAttrs(picture: Fields, pageBreakBefore: boolean): Fields {
  const num = (key: string) => (picture[key] == null ? null : Number(picture[key]))
  const lineTwips = num('imageParagraphLineTwips')
  const lineRule = lineTwips ? ((picture.imageParagraphLineRule as string | null) ?? 'auto') : null
  return {
    align: picture.imageAlign ?? null,
    indentLeft: num('imageParagraphIndentLeft'),
    indentRight: num('imageParagraphIndentRight'),
    indentFirstLine: num('imageParagraphIndentFirstLine'),
    spaceBefore: num('imageParagraphSpaceBefore'),
    spaceAfter: num('imageParagraphSpaceAfter'),
    spaceBeforeAuto: picture.imageParagraphSpaceBeforeAuto ?? null,
    spaceAfterAuto: picture.imageParagraphSpaceAfterAuto ?? null,
    lineRawTwips: lineTwips,
    lineRule,
    lineSpacing:
      lineTwips && lineRule === 'auto' ? Math.round((lineTwips / 240) * 100) / 100 : null,
    pageBreakBefore,
  }
}
