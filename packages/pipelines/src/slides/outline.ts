/**
 * The deck outline an agent writes between the style sheet and the page specs:
 * the same shape the app's planning stage produces (core hook + one entry per
 * page). The check mirrors the rules that stage is prompted with, so a CLI
 * agent gets them as findings instead of relying on having read them.
 */
/** Free of the pptx engine, like the prompts: the renderer imports this file on its own. */
export const MAX_DECK_PAGES = 60

export const PAGE_TYPES = ['cover', 'content', 'data', 'closing'] as const
export type PageType = (typeof PAGE_TYPES)[number]

export const LAYOUT_VARIANTS: Readonly<Record<PageType, readonly string[]>> = {
  cover: [
    'cover_typography_hero',
    'cover_minimal',
    'cover_split_color',
    'cover_full_image_overlay',
    'cover_magazine',
    'cover_split_image',
  ],
  content: [
    'left_text_right_image',
    'three_column_cards',
    'hero_big_number',
    'two_column_comparison',
    'timeline_horizontal',
    'full_image_text_overlay',
  ],
  data: ['kpi_cards_row', 'chart_with_insight', 'two_by_two_grid'],
  closing: ['closing_cta', 'closing_thank_you'],
}

export interface OutlinePage {
  title: string
  /** Usually a PageType; another word when the author's page is none of them */
  type: string
  layout: string
  brief: string
  image_queries: string[]
  /** Pictures to generate, one description each; only planned where generating is available */
  image_prompts?: string[]
}

export interface DeckOutline {
  topic?: string
  /** The slide size as `[width, height]` in px at 96 dpi; absent = 16:9 (1280 x 720) */
  size?: [number, number]
  core_hook: string
  pages: OutlinePage[]
}

export interface OutlineIssue {
  /** 0-based page index; absent for deck-level findings */
  page?: number
  level: 'error' | 'warning'
  message: string
}

const FILLER = /\bXX+(?:%|\b)|\blorem\b|\{\{|\[insert\b/i
/** Words a source can use in earnest: a figure not disclosed, a date not set, a to-do app. */
const STAND_IN_WORD = /\bTBD\b|\bTODO\b|\bN\/A\b/i

/** Filler is never real copy; a stand-in word can be a true answer, and is only pointed at. */
export function placeholderIn(text: string): { word: string; standIn: boolean } | null {
  const filler = FILLER.exec(text)
  if (filler) return { word: filler[0], standIn: false }
  const standIn = STAND_IN_WORD.exec(text)
  return standIn ? { word: standIn[0], standIn: true } : null
}

export function standInFinding(word: string, where: string): string {
  return `"${word}" in the ${where}: it stays where the material has no value, and a value the material has goes in its place; never an invented one`
}
const HAS_CJK = new RegExp('[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]')
const MIN_BRIEF = 40
/** Raw LLM outline budget; larger payloads are rejected before JSON.parse. */
const MAX_OUTLINE_RAW_CHARS = 512_000
/** Per-page image query budget; extras are dropped with a warning. */
const MAX_IMAGE_QUERIES_PER_PAGE = 8
/** Generating is slow and paid for; a page built on one picture needs one, a pair two. */
export const MAX_GENERATED_PICTURES_PER_PAGE = 2

/** What an outline is told where pictures can be generated: the app's outline request and the CLI guide say it in the same words. */
export const GENERATED_PICTURES_HINT = `Pictures can be generated here as well as searched for. A picture of something real (a person, a product, a place, an event, a screenshot, a logo) is searched for through image_queries and never generated. A picture that does not exist yet (an illustration, a background, a scene in this deck's own look) can be generated: the page lists it in "image_prompts", one entry per picture saying what it shows, at most ${MAX_GENERATED_PICTURES_PER_PAGE} a page. Text and figures inside a generated picture are not reliable.`

export function parseOutline(
  raw: string,
): { ok: true; outline: DeckOutline; issues: OutlineIssue[] } | { ok: false; error: string } {
  // LLM output is untrusted: refuse a megabyte dump before JSON.parse builds
  // a giant object graph from it.
  if (typeof raw !== 'string' || raw.length > MAX_OUTLINE_RAW_CHARS) {
    return { ok: false, error: `outline too large (limit ${MAX_OUTLINE_RAW_CHARS} chars)` }
  }
  let parsed: unknown
  try {
    parsed = JSON.parse(raw)
  } catch (e) {
    return { ok: false, error: `invalid JSON: ${e instanceof Error ? e.message : String(e)}` }
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    return {
      ok: false,
      error:
        'expected { "core_hook", "pages": [ { "title", "type", "layout", "brief", "image_queries" } ] }',
    }
  }
  const root = parsed as Record<string, unknown>
  if (!Array.isArray(root.pages) || root.pages.length === 0) {
    return { ok: false, error: 'the "pages" array is missing or empty' }
  }
  if (root.pages.length > MAX_DECK_PAGES) {
    return {
      ok: false,
      error: `too many pages (${root.pages.length}; the limit is ${MAX_DECK_PAGES})`,
    }
  }
  const issues: OutlineIssue[] = []
  const pages: OutlinePage[] = root.pages.map((p, i) => normalizePage(p, i, issues))
  const coreHook = typeof root.core_hook === 'string' ? root.core_hook.trim() : ''
  if (!coreHook)
    issues.push({
      level: 'error',
      message:
        '"core_hook" is missing: the one idea the deck should leave with its audience, in one short sentence',
    })
  const topic = typeof root.topic === 'string' ? root.topic.trim() : undefined
  const size = outlineSize(root.size)
  if (root.size !== undefined && !size)
    issues.push({
      level: 'warning',
      message: `"size" is not read and the deck is 16:9: it is [width, height] in px, each side ${MIN_SIDE_PX} to ${MAX_SIDE_PX}; [960, 720] is 4:3`,
    })
  checkDeck(pages, issues)
  return {
    ok: true,
    outline: { ...(topic ? { topic } : {}), ...(size ? { size } : {}), core_hook: coreHook, pages },
    issues,
  }
}

// the sides a .pptx can store, 1 to 56 inches
const MIN_SIDE_PX = 96
const MAX_SIDE_PX = 5376

function outlineSize(v: unknown): [number, number] | undefined {
  if (!Array.isArray(v) || v.length !== 2) return undefined
  const side = (n: unknown): n is number =>
    typeof n === 'number' && Number.isFinite(n) && n >= MIN_SIDE_PX && n <= MAX_SIDE_PX
  return side(v[0]) && side(v[1]) ? [Math.round(v[0]), Math.round(v[1])] : undefined
}

/**
 * What is wrong enough with a parsed outline to ask for it again, one line per
 * defect. Deck-level findings are left out of a later batch, which only
 * repeats the hook it was given. A stand-in word is a warning and not
 * among them: asked to replace a true "N/A", a model invents the figure. An
 * outline with no pages to build is not usable, however few lines that takes
 * to say.
 */
export function outlineDefects(
  outline: unknown,
  opts: { firstBatch: boolean },
): { usable: boolean; defects: string[] } {
  const r = parseOutline(JSON.stringify(outline))
  if (!r.ok) return { usable: false, defects: [r.error] }
  const defects = r.issues
    .filter((i) => i.level === 'error' && (i.page !== undefined || opts.firstBatch))
    .map((i) => (i.page !== undefined ? `page ${i.page + 1}: ${i.message}` : i.message))
  return { usable: true, defects }
}

function normalizePage(raw: unknown, i: number, issues: OutlineIssue[]): OutlinePage {
  const p = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const title = typeof p.title === 'string' ? p.title.trim() : ''
  const type = typeof p.type === 'string' ? p.type.trim() : ''
  const layout = typeof p.layout === 'string' ? p.layout.trim() : ''
  const brief = typeof p.brief === 'string' ? p.brief.trim() : ''
  const queries = Array.isArray(p.image_queries) ? p.image_queries : []
  const err = (message: string) => issues.push({ page: i, level: 'error', message })
  const warn = (message: string) => issues.push({ page: i, level: 'warning', message })

  if (!title) err('"title" is missing')
  // The type is the author's word; the library is kept by the types it was written for.
  const known = (PAGE_TYPES as readonly string[]).includes(type)
  if (!type) err('"type" is missing: the kind of page, in a word')
  if (!layout) err('"layout" is missing: a short name for how the page is composed')
  else if (known && !LAYOUT_VARIANTS[type as PageType].includes(layout)) {
    warn(`"layout" ${layout} is not in the ${type} library; fine when none of them fits`)
  }
  if (!brief) err('"brief" is missing: what goes in each region, with the real facts and figures')
  else if (brief.length < MIN_BRIEF)
    warn(`"brief" is thin (${brief.length} chars); name the content of every region`)
  const filler = FILLER.exec(brief) ?? FILLER.exec(title)
  const standIn = STAND_IN_WORD.exec(brief) ?? STAND_IN_WORD.exec(title)
  if (filler)
    err(`placeholder "${filler[0]}" in the copy; every figure and name comes from the material`)
  else if (standIn) warn(standInFinding(standIn[0], 'copy'))
  if (!Array.isArray(p.image_queries))
    warn('"image_queries" is missing; use [] for a page without photos')
  const image_queries: string[] = []
  for (const q of queries) {
    if (image_queries.length >= MAX_IMAGE_QUERIES_PER_PAGE) {
      warn(`"image_queries" capped at ${MAX_IMAGE_QUERIES_PER_PAGE} per page; extras dropped`)
      break
    }
    if (typeof q !== 'string' || !q.trim()) {
      err(
        '"image_queries" entries must be non-empty strings (an English scene query or an http(s) URL)',
      )
      continue
    }
    const s = q.trim()
    if (!/^https?:\/\//i.test(s) && HAS_CJK.test(s)) {
      warn(`image query "${s}" should be an English phrase naming a concrete scene`)
    }
    image_queries.push(s)
  }
  const image_prompts = generatedPicturePrompts(p)
  if (p.image_prompts !== undefined && !Array.isArray(p.image_prompts))
    err('"image_prompts" must be an array: one description per picture to generate')
  else if (Array.isArray(p.image_prompts) && p.image_prompts.length > image_prompts.length)
    warn(
      `"image_prompts" takes at most ${MAX_GENERATED_PICTURES_PER_PAGE} non-empty descriptions per page; extras dropped`,
    )
  return {
    title,
    type,
    layout,
    brief,
    image_queries,
    ...(image_prompts.length ? { image_prompts } : {}),
  }
}

/** The pictures a planned page asks to have generated, as the pipeline will make them. */
export function generatedPicturePrompts(page: { image_prompts?: unknown }): string[] {
  if (!Array.isArray(page.image_prompts)) return []
  return page.image_prompts
    .flatMap((q) => (typeof q === 'string' && q.trim() ? [q.trim()] : []))
    .slice(0, MAX_GENERATED_PICTURES_PER_PAGE)
}

function checkDeck(pages: OutlinePage[], issues: OutlineIssue[]): void {
  if (pages[0] && pages[0].type !== 'cover') {
    issues.push({ page: 0, level: 'warning', message: 'the first page is not a cover' })
  }
  const last = pages.length - 1
  if (pages.length > 2 && pages[last] && pages[last].type !== 'closing') {
    issues.push({ page: last, level: 'warning', message: 'the last page is not a closing page' })
  }
  const body = pages
    .map((p, i) => ({ p, i }))
    .filter(({ p }) => p.type !== 'cover' && p.type !== 'closing')
  for (let k = 1; k < body.length; k++) {
    const prev = body[k - 1]!
    const cur = body[k]!
    if (cur.p.layout && cur.p.layout === prev.p.layout && cur.i === prev.i + 1) {
      issues.push({
        page: cur.i,
        level: 'warning',
        message: `layout ${cur.p.layout} repeats the previous page's; vary the composition`,
      })
    }
  }
  const distinct = new Set(body.map(({ p }) => p.layout).filter(Boolean))
  if (body.length >= 4 && distinct.size < 3) {
    issues.push({
      level: 'warning',
      message: `only ${distinct.size} layout variant(s) across ${body.length} body pages; use at least three`,
    })
  }
}
