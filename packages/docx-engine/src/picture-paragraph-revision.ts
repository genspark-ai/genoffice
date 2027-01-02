/**
 * A tracked change that covers a whole picture paragraph. Word writes an
 * inserted or deleted In Line with Text picture as the paragraph's runs inside
 * w:ins / w:del, with its paragraph mark marked the same way in pPr/rPr
 * (ECMA-376 17.13.5.14 ins, 17.13.5.15 del, 17.13.5.16 del on the mark): the
 * paragraph as a whole is inserted or deleted. Accepting a deletion removes the
 * paragraph, rejecting an insertion removes it; the other two keep it and drop
 * the markers.
 */
import { liveTextOfDeletedBlock } from './revision-xml'
import type { RevisionInfo } from './types'

export type PictureParagraphRevision = { kind: 'ins' | 'del' } & RevisionInfo

const attr = (tag: string, name: string): string | undefined => {
  const m = new RegExp(`\\s${name}="([^"]*)"`).exec(tag)
  return m ? m[1] : undefined
}

function recordOf(tag: string): RevisionInfo {
  const date = attr(tag, 'w:date')
  const dateUtc = attr(tag, 'w16du:dateUtc')
  const id = attr(tag, 'w:id')
  return {
    author: attr(tag, 'w:author') ?? '',
    ...(date ? { date } : {}),
    ...(dateUtc ? { dateUtc } : {}),
    ...(id ? { id } : {}),
  }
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
  return { kind, ...recordOf(open) }
}

/**
 * The w:del tag, still open, that a save writes on the mark and on every run of a paragraph
 * deleted as a whole: one record, so one change. Word gives each a record of its own, and
 * those read one by one. Null when anything else stands in the paragraph, or a range that
 * goes on in another one: a save writes this form only where it reads back.
 */
function sharedDeletion(xml: string): string | null {
  const body = xml.replace(/<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/, '')
  const pPr = /^<w:p(?:\s[^>]*)?>(<w:pPr>[\s\S]*?<\/w:pPr>)/.exec(body)?.[1] ?? ''
  const record = /<w:rPr>(?:<w:ins\b[^>]*\/>)?(<w:del\b[^>]*)\/>/.exec(pPr)?.[1]
  if (!record || /<(?:w:ruby|w:txbxContent|w:sectPr|m:\w+)\b/.test(body)) return null
  const ranges = new Set<string>()
  let rest = body.replace(pPr, '')
  // a blank line has only its mark, and goes alone when nothing at all stands in it
  if (rest.includes(`${record}>`))
    rest = rest
      .replace(/<w:del\b[^>]*>[\s\S]*?<\/w:del>|<\/?w:(?:ins|hyperlink|proofErr)\b[^>]*>/g, '')
      .replace(
        /<w:(bookmark|commentRange)(?:Start|End)\b[^>]*?(\sw:id="[^"]*")[^>]*>/g,
        (_, kind, id) => {
          if (!ranges.delete(kind + id)) ranges.add(kind + id)
          return ''
        },
      )
  return ranges.size === 0 && /^<w:p(?:\s[^>]*)?>\s*<\/w:p>$/.test(rest) ? record : null
}

export function wholeParagraphDeletion(xml: string): RevisionInfo | null {
  const record = sharedDeletion(xml)
  return record === null ? null : recordOf(record)
}

/**
 * The paragraph with its `kind` change dropped and its content kept (an accepted
 * insertion, a rejected deletion): the run wrappers unwrap, the mark's marker goes, and
 * deleted text is ordinary text again. What somebody else deleted in a paragraph deleted
 * as a whole stays deleted.
 */
export function dropPictureParagraphRevision(xml: string, kind: 'ins' | 'del'): string {
  const record = kind === 'del' ? sharedDeletion(xml) : null
  const change = new RegExp(`<w:${kind}\\b[^>]*/>|<w:${kind}\\b[^>]*>([\\s\\S]*?)</w:${kind}>`, 'g')
  const out = xml.replace(change, (found: string, content = '') => {
    if (record !== null && !found.startsWith(record)) return found
    return kind === 'del' ? liveTextOfDeletedBlock(content) : content
  })
  // a mark rPr left empty by the marker's removal, and the pPr that came for it
  return out.replace(/<w:rPr>\s*<\/w:rPr>/g, '').replace(/<w:pPr>\s*<\/w:pPr>/, '')
}
