/**
 * The AI panel's list of pending changes, one row per change as its reader
 * thinks of it rather than one per recorded revision. A rewrite is recorded as
 * the old text struck through with the new text right after it — two revisions
 * a paragraph, the old ones all ahead of the new ones — and a list of those
 * reads as a run of deletions. Here the deleted text and the inserted text
 * that replaces it are one "replaced" row, accepted or rejected together.
 *
 * Layered over the Reviewing Pane's entries without touching the recorder:
 * accept / reject still act on the revisions a row holds.
 */
import type { Node as PmNode } from '@tiptap/pm/model'
import { EXCERPT_CHARS, type ReviewEntry } from './revision-filters'
import type { RevisionRange } from './revisions'

export interface ReviewGroup {
  /**
   * replace: text went and text came in its place; insert / delete: one side
   * only; format: the text that went and the text that came are the same, so
   * what changed is not the wording; single: any other revision, on its own
   */
  kind: 'replace' | 'insert' | 'delete' | 'format' | 'single'
  /** the revisions the row stands for, in document order */
  entries: ReviewEntry[]
  /** the row's text; for a replace, the text that goes */
  text: string
  /** replace only: the text that comes */
  newText?: string
}

type Role = 'old' | 'new' | 'transient'

/** which side of a rewrite a revision is; null for kinds that list on their own */
function roleOf(rev: RevisionRange): Role | null {
  if (rev.story) return null
  // inserted and then deleted while still pending: it is in neither the
  // document before the change nor the one after
  if (rev.overlapped) return rev.kind === 'ins' || rev.kind === 'del' ? 'transient' : null
  if (rev.kind === 'del' || rev.kind === 'blockDel') return 'old'
  if (rev.kind === 'ins' || rev.kind === 'blockIns') return 'new'
  return null
}

/**
 * Records that say nothing a reader would call a change of their own when the
 * text they sit on was itself inserted or deleted: a new paragraph is recorded
 * as its mark and its text, and may carry its style as a format change too.
 * Listed one by one they read as "insert paragraph mark / insert / insert
 * paragraph mark / insert" down a written piece.
 */
const COMPANION_KINDS = new Set<RevisionRange['kind']>([
  'paraMarkIns',
  'paraMarkDel',
  'pPrChange',
  'paraMarkRPrChange',
  'rPrChange',
  'numberingChange',
])

const clamp = (doc: PmNode, pos: number) => Math.max(0, Math.min(pos, doc.content.size))

/** nothing a reader would see sits between the two positions (block boundaries and blank paragraphs do not count) */
function touching(doc: PmNode, from: number, to: number): boolean {
  if (to <= from) return true
  return doc.textBetween(clamp(doc, from), clamp(doc, to), '', '\ufffc').trim() === ''
}

const squash = (text: string) => text.replace(/\s+/g, ' ').trim()

function textOf(doc: PmNode, revs: RevisionRange[]): string {
  return squash(
    revs.map((r) => doc.textBetween(clamp(doc, r.from), clamp(doc, r.to), ' ', ' ')).join(' '),
  )
}

function cut(text: string, from = 0): string {
  const rest = from > 0 ? text.slice(from).trimStart() : text
  return (
    (from > 0 ? '…' : '') +
    (rest.length > EXCERPT_CHARS ? `${rest.slice(0, EXCERPT_CHARS - 1)}…` : rest)
  )
}

/** characters kept ahead of the first difference, so the reader sees where in the sentence it is */
const LEAD_CONTEXT = 6

/**
 * Excerpts of a rewrite's two sides, opening where they first differ: a polish
 * keeps most of a paragraph's opening, and two excerpts cut from the start
 * would read the same.
 */
export function replaceExcerpts(oldText: string, newText: string): [string, string] {
  let same = 0
  const max = Math.min(oldText.length, newText.length)
  while (same < max && oldText[same] === newText[same]) same++
  // not between the halves of a surrogate pair
  if (same > 0 && /[\uD800-\uDBFF]/.test(oldText[same - 1]!)) same--
  const lead = same - LEAD_CONTEXT
  // a few characters trimmed buys nothing and costs the sentence its opening
  const from = lead > LEAD_CONTEXT ? lead : 0
  return [cut(oldText, from), cut(newText, from)]
}

interface Member {
  entry: ReviewEntry
  role: Role
}

interface OpenGroup {
  members: Member[]
  /** format / paragraph-mark records riding on the group's text */
  companions: ReviewEntry[]
}

function build(doc: PmNode, group: OpenGroup): ReviewGroup {
  const { members } = group
  const entries = [...members.map((m) => m.entry), ...group.companions].sort(
    (a, b) => a.index - b.index,
  )
  const revsOf = (role: Role) => members.filter((m) => m.role === role).map((m) => m.entry.rev)
  const oldText = textOf(doc, revsOf('old'))
  const newText = textOf(doc, revsOf('new'))
  // a blank paragraph that text took over is not text that went
  const hasOld = revsOf('old').some((rev) => {
    const node = doc.nodeAt(rev.from)
    return !node?.isTextblock || node.content.size > 0
  })
  const hasNew = members.some((m) => m.role === 'new')
  if (hasOld && hasNew) {
    if (oldText === newText) return { kind: 'format', entries, text: cut(newText) }
    const [text, next] = replaceExcerpts(oldText, newText)
    return { kind: 'replace', entries, text, newText: next }
  }
  if (hasNew) return { kind: 'insert', entries, text: cut(newText) }
  // text written and taken back before anyone resolved it leaves either way
  return { kind: 'delete', entries, text: cut(hasOld ? oldText : textOf(doc, revsOf('transient'))) }
}

/** every character a reader would see in the range lies inside one of the members' ranges */
function covered(doc: PmNode, rev: RevisionRange, members: Member[]): boolean {
  let at = rev.from
  for (const m of members) {
    const r = m.entry.rev
    if (r.to <= at) continue
    if (r.from >= rev.to) break
    if (r.from > at && !touching(doc, at, r.from)) return false
    at = Math.max(at, r.to)
  }
  return at >= rev.to || touching(doc, at, rev.to)
}

/**
 * Rows for the list. A row gathers one reviewer's deletions and the insertions
 * that follow them with nothing kept in between; a deletion after an insertion
 * opens the next row, so two rewrites back to back stay two rows. The
 * paragraph-mark and format records of text a row already holds go with it.
 */
export function groupReviewEntries(doc: PmNode, entries: ReviewEntry[]): ReviewGroup[] {
  // first the text: who replaced what
  const groups: OpenGroup[] = []
  const groupOf = new Map<ReviewEntry, OpenGroup>()
  let open: OpenGroup | null = null
  let seenNew = false
  for (const entry of entries) {
    const role = roleOf(entry.rev)
    if (!role) {
      // a companion does not part the text on either side of it; any other record does
      if (!COMPANION_KINDS.has(entry.rev.kind) || entry.rev.story) open = null
      continue
    }
    const last = open?.members[open.members.length - 1]?.entry.rev
    const joins =
      !!last &&
      last.author === entry.rev.author &&
      touching(doc, last.to, entry.rev.from) &&
      !(role === 'old' && seenNew)
    if (!open || !joins) {
      open = { members: [], companions: [] }
      groups.push(open)
      seenNew = false
    }
    open.members.push({ entry, role })
    groupOf.set(entry, open)
    if (role === 'new') seenNew = true
  }
  // then the companions: one whose whole range is that text belongs to its row
  for (const entry of entries) {
    const rev = entry.rev
    if (rev.story || !COMPANION_KINDS.has(rev.kind)) continue
    const home = groups.find((g) => {
      const first = g.members[0]!.entry.rev
      const end = g.members.reduce((max, m) => Math.max(max, m.entry.rev.to), 0)
      return (
        first.author === rev.author &&
        rev.from <= end &&
        rev.to >= first.from &&
        covered(doc, rev, g.members)
      )
    })
    if (!home) continue
    home.companions.push(entry)
    groupOf.set(entry, home)
  }
  // a row sits where its first record does
  const out: ReviewGroup[] = []
  const emitted = new Set<OpenGroup>()
  for (const entry of entries) {
    const group = groupOf.get(entry)
    if (!group) out.push({ kind: 'single', entries: [entry], text: entry.excerpt })
    else if (!emitted.has(group)) {
      emitted.add(group)
      out.push(build(doc, group))
    }
  }
  return out
}
