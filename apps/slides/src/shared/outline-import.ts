import { parseRtfParagraphs } from './outline-rtf'

/** One slide of an imported outline: its title and the body lines under it. */
export interface OutlineSlide {
  title: string
  bullets: { level: number; text: string }[]
}

export type OutlineKind = 'tabs' | 'markdown' | 'rtf'

export const OUTLINE_EXTENSIONS = ['txt', 'rtf', 'md', 'markdown', 'docx'] as const

export const MAX_OUTLINE_SLIDES = 500
const MAX_LEVEL = 8

/** the file's outline rule: Word files and Markdown carry headings, plain text carries tabs */
export function outlineKindFor(ext: string): OutlineKind {
  const kind = ext.toLowerCase()
  return kind === 'txt' ? 'tabs' : kind === 'rtf' ? 'rtf' : 'markdown'
}

class Builder {
  readonly slides: OutlineSlide[] = []
  /** past the cap: the slides left out take their body lines with them */
  private full = false
  title(text: string): void {
    if (!text) return
    this.full = this.slides.length >= MAX_OUTLINE_SLIDES
    if (!this.full) this.slides.push({ title: text, bullets: [] })
  }
  bullet(level: number, text: string): void {
    if (!text || this.full) return
    if (this.slides.length === 0) return this.title(text)
    this.slides.at(-1)!.bullets.push({ level: Math.min(Math.max(level, 0), MAX_LEVEL), text })
  }
}

/** Plain text: a line with no tab starts a slide, each leading tab is one level deeper. */
function fromTabs(text: string): OutlineSlide[] {
  const out = new Builder()
  for (const raw of text.split(/\r?\n/)) {
    const line = raw.replace(/\s+$/, '')
    if (!line.trim()) continue
    const tabs = /^\t*/.exec(line)![0].length
    const body = line.trim()
    if (tabs === 0) out.title(body)
    else out.bullet(tabs - 1, body)
  }
  return out.slides
}

// a closing run of # counts only after a space: "# C#" is the heading C#
const HEADING = /^(#{1,6})\s+(.*?)(?:\s+#+)?\s*$/
const LIST_ITEM = /^(\s*)(?:[-*+]|\d+[.)])\s+(.*)$/

/**
 * Headings: level 1 starts a slide, each deeper heading is one level of body
 * text. List items and plain paragraphs sit under the heading above them. A
 * text without any heading is an outline of paragraphs: each starts a slide.
 */
function fromMarkdown(text: string): OutlineSlide[] {
  // what a code fence holds is not outline text, and a # in it is no heading
  let fenced = false
  const lines = text.split(/\r?\n/).filter((raw) => {
    if (/^(```|~~~)/.test(raw.trim())) {
      fenced = !fenced
      return false
    }
    return !fenced && raw.trim() !== ''
  })
  const hasHeading = lines.some((l) => HEADING.test(l.trim()))
  const out = new Builder()
  let under = 0
  for (const raw of lines) {
    const trimmed = raw.trim()
    const heading = HEADING.exec(trimmed)
    if (heading) {
      const level = heading[1]!.length
      const body = heading[2]!.trim()
      if (!body) continue
      if (level === 1) {
        out.title(body)
        under = 0
      } else {
        out.bullet(level - 2, body)
        under = level - 1
      }
      continue
    }
    const item = LIST_ITEM.exec(raw)
    if (item) {
      const indent = item[1]!.replace(/\t/g, '  ').length
      out.bullet(under + Math.floor(indent / 2), item[2]!.trim())
    } else if (hasHeading) {
      out.bullet(under, trimmed)
    } else {
      out.title(trimmed)
    }
  }
  return out.slides
}

/**
 * RTF: Heading 1 starts a slide and each deeper heading is one level of body
 * text, as in a Word outline. A file without headings is read like plain text.
 */
function fromRtf(rtf: string): OutlineSlide[] {
  const paragraphs = (parseRtfParagraphs(rtf) ?? []).filter((p) => p.text.trim())
  if (!paragraphs.some((p) => p.heading)) {
    return fromTabs(paragraphs.map((p) => '\t'.repeat(p.listLevel) + p.text).join('\n'))
  }
  const out = new Builder()
  let under = 0
  for (const p of paragraphs) {
    const body = p.text.trim()
    if (p.heading === 1) {
      out.title(body)
      under = 0
    } else if (p.heading) {
      out.bullet(p.heading - 2, body)
      under = p.heading - 1
    } else {
      out.bullet(under + p.listLevel, body)
    }
  }
  return out.slides
}

export function parseOutline(text: string, kind: OutlineKind): OutlineSlide[] {
  return kind === 'tabs' ? fromTabs(text) : kind === 'rtf' ? fromRtf(text) : fromMarkdown(text)
}

const TITLE_PH = new Set(['title', 'ctrTitle'])
const BODY_PH = new Set(['body', 'obj', ''])

/** the deck's title-and-content layout: by type, else the first with a title over a body */
export function outlineLayoutPath(
  layouts: readonly {
    path: string
    layoutType: string
    placeholders: readonly { type: string }[]
  }[],
): string | null {
  const byType = layouts.find((l) => l.layoutType === 'obj')
  if (byType) return byType.path
  const fits = layouts.find(
    (l) =>
      l.placeholders.some((p) => p.type === 'title') &&
      l.placeholders.some((p) => BODY_PH.has(p.type)),
  )
  return fits?.path ?? null
}

/** the title and body placeholders of a slide made from that layout */
export function outlinePlaceholders(
  elements: readonly { id: string; type: string; placeholder?: string }[],
): { title?: string; body?: string } {
  const texts = elements.filter((el) => el.type === 'text' || el.type === 'shape')
  const title = texts.find((el) => el.placeholder !== undefined && TITLE_PH.has(el.placeholder))
  const body = texts.find((el) => el.placeholder !== undefined && BODY_PH.has(el.placeholder))
  return { ...(title ? { title: title.id } : {}), ...(body ? { body: body.id } : {}) }
}
