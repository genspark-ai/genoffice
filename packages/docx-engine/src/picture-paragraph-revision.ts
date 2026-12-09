/**
 * A tracked change that covers a whole picture paragraph. Word writes an
 * inserted or deleted In Line with Text picture as the paragraph's runs inside
 * w:ins / w:del, with its paragraph mark marked the same way in pPr/rPr
 * (ECMA-376 17.13.5.14 ins, 17.13.5.15 del, 17.13.5.16 del on the mark): the
 * paragraph as a whole is inserted or deleted. Accepting a deletion removes the
 * paragraph, rejecting an insertion removes it; the other two keep it and drop
 * the markers.
 */
import type { RevisionInfo } from './types'

export type PictureParagraphRevision = { kind: 'ins' | 'del' } & RevisionInfo

const attr = (tag: string, name: string): string | undefined => {
  const m = new RegExp(`\\s${name}="([^"]*)"`).exec(tag)
  return m ? m[1] : undefined
}

/**
 * The revision covering the picture paragraph `xml` when its mark and every
 * run sit in one kind of change; null when anything stays outside it (text or
 * a picture not wrapped, a mark not marked, or both kinds).
 */
export function pictureParagraphRevision(xml: string): PictureParagraphRevision | null {
  const pPr = /<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(xml)
  const mark = pPr ? /<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/.exec(pPr[0]) : null
  if (!mark) return null
  const markDel = /<w:del\b/.test(mark[1])
  const markIns = /<w:ins\b/.test(mark[1])
  if (markDel === markIns) return null
  const kind = markDel ? 'del' : 'ins'
  const body = pPr ? xml.slice(pPr.index + pPr[0].length) : xml
  const wrappers = [...body.matchAll(new RegExp(`<w:${kind}\\b[^>]*>[\\s\\S]*?</w:${kind}>`, 'g'))]
  if (wrappers.length === 0) return null
  // nothing drawn or written may stay outside the change
  const outside = wrappers.reduce((rest, w) => rest.replace(w[0], ''), body)
  if (/<w:(?:drawing|pict|t|tab|br|sym)\b/.test(outside)) return null
  if (!wrappers.some((w) => /<w:drawing\b|<w:pict\b/.test(w[0]))) return null
  const open = /^<w:(?:ins|del)\b[^>]*>/.exec(wrappers[0][0])![0]
  const author = attr(open, 'w:author') ?? ''
  const date = attr(open, 'w:date')
  const dateUtc = attr(open, 'w16du:dateUtc')
  const id = attr(open, 'w:id')
  return {
    kind,
    author,
    ...(date ? { date } : {}),
    ...(dateUtc ? { dateUtc } : {}),
    ...(id ? { id } : {}),
  }
}

/**
 * The picture paragraph with its `kind` change dropped and its content kept
 * (an accepted insertion, a rejected deletion): the run wrappers unwrap, the
 * mark's marker goes, and deleted text is ordinary text again.
 */
export function dropPictureParagraphRevision(xml: string, kind: 'ins' | 'del'): string {
  let out = xml
    .replace(new RegExp(`<w:${kind}\\b[^>]*/>`, 'g'), '')
    .replace(new RegExp(`<w:${kind}\\b[^>]*>([\\s\\S]*?)</w:${kind}>`, 'g'), '$1')
  if (kind === 'del') {
    out = out.replace(/<w:delText\b([^>]*)>/g, '<w:t$1>').replace(/<\/w:delText>/g, '</w:t>')
  }
  // a mark rPr left empty by the marker's removal
  return out.replace(/<w:rPr>\s*<\/w:rPr>/g, '')
}
