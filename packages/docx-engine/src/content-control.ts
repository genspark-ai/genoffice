// Block-level content controls (w:sdt): the metadata a control carries and the
// bytes a newly created one is written as. A control wraps body blocks
// (paragraphs, tables) so a consumer can find them by tag and confirm they
// were not reflowed.

/**
 * The lock states a block-level content control can carry (w:sdtPr/w:lock
 * @w:val). 'none' writes no w:lock element at all.
 */
export const CONTENT_CONTROL_LOCKS = [
  'none',
  'sdtLocked',
  'contentLocked',
  'sdtContentLocked',
] as const

export type ContentControlLock = (typeof CONTENT_CONTROL_LOCKS)[number]

/** what a content control carries */
export interface ContentControlSpec {
  /** programmatic tag (w:sdtPr/w:tag @w:val) */
  tag?: string
  /** human-visible title (w:sdtPr/w:alias @w:val) */
  title?: string
  /** lock state; 'none' (the default) writes no w:lock element */
  lock?: ContentControlLock
  /** control id (w:sdtPr/w:id @w:val); empty = the caller assigns one */
  id?: string
}

/** the lock states a control can carry, 'none' included */
export function isContentControlLock(value: unknown): value is ContentControlLock {
  return typeof value === 'string' && (CONTENT_CONTROL_LOCKS as readonly string[]).includes(value)
}

/** the opening and closing bytes of a block-level content control */
export interface ContentControlShell {
  /** <w:sdt><w:sdtPr>…</w:sdtPr><w:sdtContent> */
  openXml: string
  /** </w:sdtContent></w:sdt> */
  closeXml: string
}

const escapeAttr = (value: string): string =>
  value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/**
 * The opening and closing bytes of a block-level content control (w:sdt).
 * The w:sdtPr children follow the CT_SdtPr order (alias, tag, id, lock, then
 * the control type), so Word accepts the control as written.
 */
export function buildContentControlXml(spec: ContentControlSpec): ContentControlShell {
  const pr: string[] = []
  if (spec.title) pr.push(`<w:alias w:val="${escapeAttr(spec.title)}"/>`)
  if (spec.tag) pr.push(`<w:tag w:val="${escapeAttr(spec.tag)}"/>`)
  if (spec.id) pr.push(`<w:id w:val="${escapeAttr(spec.id)}"/>`)
  if (spec.lock && spec.lock !== 'none') pr.push(`<w:lock w:val="${spec.lock}"/>`)
  pr.push('<w:richText/>')
  return {
    openXml: `<w:sdt><w:sdtPr>${pr.join('')}</w:sdtPr><w:sdtContent>`,
    closeXml: '</w:sdtContent></w:sdt>',
  }
}

/**
 * The next free control id (w:sdtPr/w:id) in a document: Word keeps the ids
 * unique across the file, so a new control takes the next number.
 */
export function nextContentControlId(documentXml: string): number {
  let max = 0
  for (const m of documentXml.matchAll(/<w:sdtPr>([\s\S]*?)<\/w:sdtPr>/g)) {
    const id = /<w:id[^>]*\bw:val=(?:"(\d+)"|'(\d+)')/.exec(m[1] ?? '')
    const value = Number(id?.[1] ?? id?.[2] ?? 0)
    if (Number.isFinite(value)) max = Math.max(max, value)
  }
  return max + 1
}

const SHELL_HALF =
  /<w:sdt(?:\s[^>]*)?>(?:(?!<w:sdtContent|<w:sdt[\s>])[\s\S])*<w:sdtContent>|<\/w:sdtContent>\s*<\/w:sdt>/g

/**
 * A block's bytes apart from the halves of block-level content controls that
 * open or close on it: the first block of a control carries its opening and
 * the last one its closing, so neither is an element on its own. Where one
 * control follows another, a block carries the closing of its own and the
 * opening of the next.
 */
export function splitContentControlHalves(xml: string): {
  head: string
  body: string
  tail: string
} {
  const halves: Array<{ start: number; end: number }> = []
  const open: typeof halves = []
  for (const { 0: tag, index } of xml.matchAll(SHELL_HALF)) {
    const half = { start: index, end: index + tag.length }
    if (!tag.startsWith('</')) open.push(half)
    else if (!open.pop()) halves.push(half)
  }
  halves.push(...open)
  let from = 0
  while (halves.length > 0 && !xml.slice(from, halves[0].start).trim()) from = halves.shift()!.end
  const to = halves[0]?.start ?? xml.length
  return { head: xml.slice(0, from), body: xml.slice(from, to), tail: xml.slice(to) }
}
