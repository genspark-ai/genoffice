import { posix } from 'node:path'
import JSZip from 'jszip'
import { findReplaceStoryXml } from '@genoffice/docx-engine'
import { revisionParts, type OpenDocument } from './docx'

/**
 * findReplace over the parts the editor never loads (genoffice#3021): headers, footers and
 * comments are patched as XML at the w:t level and ride the save as whole-part replacements,
 * the way accept_changes / reject_changes reach them.
 */

const PART_SCOPES = ['headers', 'footers', 'comments'] as const
type PartScope = (typeof PART_SCOPES)[number]
export type StoryScope = 'document' | PartScope

export const COMMENTS_PART = 'word/comments.xml'
const DOC_RELS = 'word/_rels/document.xml.rels'
const HF_PART_RE = /^word\/(header|footer)\d*\.xml$/
const COMMENT_RE = /<w:comment\s[^>]*>[\s\S]*?<\/w:comment>/g

const HF_WRITERS = new Set(['set_header_footer', 'set_watermark'])
const COMMENT_WRITERS = new Set([
  'add_comment',
  'reply_comment',
  'resolve_comment',
  'delete_comment',
])

const OWN_APPLY = 'apply the two in separate `genoffice docs apply` runs'

const isPartScope = (v: unknown): v is PartScope => PART_SCOPES.includes(v as PartScope)

/** the scopes of a findReplace whose target names parts; null for every other op */
export function storyScopes(
  op: Record<string, unknown>,
): { scopes?: StoryScope[]; error?: string } | null {
  if (op.op !== 'findReplace' || !op.target || typeof op.target !== 'object') return null
  const target = op.target as Record<string, unknown>
  const listed = Array.isArray(target.scope)
  if (!listed && !isPartScope(target.scope)) return null
  const scopes = new Set<StoryScope>()
  for (const entry of listed ? (target.scope as unknown[]) : [target.scope]) {
    if (entry === 'document' || entry === 'body') scopes.add('document')
    else if (isPartScope(entry)) scopes.add(entry)
    else
      return {
        error: `findReplace: target.scope lists "document" (the body), "headers", "footers" or "comments"; got ${JSON.stringify(entry)}`,
      }
  }
  if (scopes.size === 0) return { error: 'findReplace: target.scope must name at least one part' }
  if (Object.keys(target).some((key) => key !== 'scope'))
    return {
      error:
        'findReplace: a target that names headers, footers or comments takes scope only; block selectors address the body, so give them to a separate findReplace',
    }
  return { scopes: [...scopes] }
}

/** a header/footer or comment op that would overwrite, or be lost under, a part findReplace of the same batch */
export function storyEditClash(doc: OpenDocument, name: string): string | null {
  const edited = doc.side.storyTextEdited
  if (HF_WRITERS.has(name) && (edited.has('headers') || edited.has('footers')))
    return `${name} cannot follow a findReplace on headers or footers in one batch; ${OWN_APPLY}`
  if (COMMENT_WRITERS.has(name) && edited.has('comments'))
    return `${name} cannot follow a findReplace on comments in one batch; ${OWN_APPLY}`
  return null
}

const partNumber = (path: string): number => Number(/\d+/.exec(path)?.[0] ?? 0)

async function referencedHfParts(doc: OpenDocument): Promise<Map<string, string>> {
  const parts = await revisionParts(doc)
  const zip = await JSZip.loadAsync(doc.parsed.internal.originalBytes)
  const rels = await zip.file(DOC_RELS)?.async('string')
  const referenced = new Set(
    [...(rels ?? '').matchAll(/\sTarget="([^"]+)"/g)].map(([, target]) =>
      target!.startsWith('/') ? target!.slice(1) : posix.normalize(`word/${target!}`),
    ),
  )
  const out = new Map<string, string>()
  for (const [path, xml] of parts) {
    if (!HF_PART_RE.test(path)) continue
    if (rels && !referenced.has(path)) continue
    out.set(path, xml)
  }
  return new Map([...out].sort(([a], [z]) => partNumber(a) - partNumber(z) || a.localeCompare(z)))
}

async function commentsXml(doc: OpenDocument): Promise<string | null> {
  if (doc.side.commentsXml === undefined) {
    const zip = await JSZip.loadAsync(doc.parsed.internal.originalBytes)
    doc.side.commentsXml = (await zip.file(COMMENTS_PART)?.async('string')) ?? null
  }
  return doc.side.commentsXml
}

function describe(scope: PartScope, hits: Array<[string, number]>): string {
  const total = hits.reduce((sum, [, n]) => sum + n, 0)
  const where = hits.map(([label, n]) => `${label}: ${n}`).join(', ')
  return `${scope}: ${total} occurrence(s)${where ? ` (${where})` : ''}`
}

export interface StoryFindReplaceEnv {
  /** --track: the body records revisions; the parts are edited as plain XML and cannot */
  tracked: boolean
  /** the same op without its target, through the editor; `none` = the body has no match */
  runBody(op: Record<string, unknown>): Promise<{ output: string; error: boolean; none: boolean }>
  /** op-shape errors (find / replace / matchCase) as the editor reports them */
  validate(op: Record<string, unknown>): string | null
}

export async function findReplaceInStories(
  doc: OpenDocument,
  op: Record<string, unknown>,
  scopes: StoryScope[],
  env: StoryFindReplaceEnv,
): Promise<{ output?: string; error?: string }> {
  const { side } = doc
  const parts = scopes.filter(isPartScope)
  const { target: _target, ...bodyOp } = op
  if (parts.length === 0) {
    const body = await env.runBody(bodyOp)
    return body.error || body.none ? { error: body.output } : { output: body.output }
  }
  if (env.tracked)
    return {
      error:
        'findReplace on headers, footers or comments is not recorded as a tracked change: run it without --track (the body can be tracked in its own `genoffice docs apply`)',
    }
  const hf = parts.includes('headers') || parts.includes('footers')
  if (hf && (side.hfDirty.size > 0 || side.hfSection.size > 0 || side.watermark !== undefined))
    return {
      error: `findReplace on headers or footers cannot follow set_header_footer / set_watermark in one batch; ${OWN_APPLY}`,
    }
  if (parts.includes('comments') && side.commentsDirty)
    return {
      error: `findReplace on comments cannot follow a comment op in one batch; ${OWN_APPLY}`,
    }
  const invalid = env.validate(bodyOp)
  if (invalid) return { error: invalid }

  const lines: string[] = []
  let changed = false
  if (scopes.includes('document')) {
    const body = await env.runBody(bodyOp)
    if (body.error) return { error: body.output }
    changed = !body.none
    lines.push(`body: ${body.none ? '0 occurrence(s)' : body.output}`)
  }

  const find = String(op.find)
  const replace = String(op.replace)
  const options = { matchCase: op.matchCase !== false }
  const fold = (s: string) => (options.matchCase ? s : s.toLowerCase())
  if (hf) {
    const hits: Record<'headers' | 'footers', Array<[string, number]>> = {
      headers: [],
      footers: [],
    }
    for (const [path, xml] of await referencedHfParts(doc)) {
      const scope = path.startsWith('word/header') ? 'headers' : 'footers'
      if (!parts.includes(scope)) continue
      const r = findReplaceStoryXml(xml, find, replace, options)
      if (r.xml === xml) continue
      side.revisionParts!.set(path, r.xml)
      side.revisionPartsDirty.add(path)
      side.storyTextEdited.add(scope)
      hits[scope].push([path, r.occurrences])
    }
    for (const scope of ['headers', 'footers'] as const)
      if (parts.includes(scope)) lines.push(describe(scope, hits[scope]))
    changed ||= hits.headers.length + hits.footers.length > 0
  }
  if (parts.includes('comments')) {
    const hits: Array<[string, number]> = []
    const xml = await commentsXml(doc)
    if (xml !== null) {
      const next = xml.replace(COMMENT_RE, (entry) => {
        const r = findReplaceStoryXml(entry, find, replace, options)
        if (r.xml === entry) return entry
        const id = /w:id="([^"]+)"/.exec(entry)?.[1] ?? '?'
        hits.push([`comment ${id}`, r.occurrences])
        side.comments = side.comments.map((c) =>
          c.id === id ? { ...c, text: replacePlain(c.text, find, replace, fold) } : c,
        )
        return r.xml
      })
      if (next !== xml) {
        side.commentsXml = next
        side.commentsXmlDirty = true
        side.storyTextEdited.add('comments')
        changed = true
      }
    }
    lines.push(describe('comments', hits))
  }
  if (!changed)
    return {
      error: `No matching blocks: the text does not occur in ${scopes.map((s) => (s === 'document' ? 'the body' : s)).join(', ')}; the document was not changed.`,
    }
  return { output: lines.join('; ') }
}

/** the listed comment text of this session, kept in step with the patched part */
function replacePlain(
  text: string,
  find: string,
  replace: string,
  fold: (s: string) => string,
): string {
  const hay = fold(text)
  const needle = fold(find)
  if (hay.length !== text.length) return text
  let out = ''
  let cursor = 0
  for (let at = hay.indexOf(needle); at !== -1; at = hay.indexOf(needle, cursor)) {
    out += text.slice(cursor, at) + replace
    cursor = at + needle.length
  }
  return out + text.slice(cursor)
}
