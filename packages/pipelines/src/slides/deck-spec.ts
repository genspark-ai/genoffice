/**
 * Multi-page spec → one pptx: every page is built with buildPagePptx and the
 * results are merged in order, exactly how the app lands generated pages.
 */
import {
  mergeSlideFromPptx,
  openPptx,
  autofitGeneratedTextBoxes,
  promoteSlideBackground,
  savePptx,
} from '@genoffice/pptx-engine'
import {
  buildPagePptx,
  canvasForSlideSize,
  PAGE_WARNINGS_KEY,
  parsePageSpecObject,
  SPEC_CANVAS_H,
  SPEC_CANVAS_W,
  validSlideSize,
  type BuildPageDeps,
  type PageSpec,
  type ParseSpecOptions,
  type SlideSizeEmu,
} from './page-spec'
import { EMU_PER_PX_96 } from '@genoffice/pptx-render'
import { parseLenientJson } from './lenient-json'
import { MAX_DECK_PAGES } from './outline'
import { expandPageLayout, type LayoutEnv } from './layout-containers'
import { parseDeckStyle, resolvePageStyles, type DeckStyle } from './deck-style'

export { MAX_DECK_PAGES }
/** Raw LLM deck-spec budget; larger payloads are rejected before JSON.parse. */
export const MAX_DECK_SPEC_RAW_CHARS = 2_000_000
/** CLI spec files may inline data: URL images, so the file budget is far wider. */
export const MAX_LOCAL_DECK_SPEC_RAW_CHARS = 64_000_000

export interface DeckSpec {
  pages: PageSpec[]
  /** Slide size of the deck; absent = 16:9 */
  size?: SlideSizeEmu
}

/** `"size": [width, height]` in canvas px (96 dpi): `[960, 720]` is 4:3, `[794, 1123]` A4 portrait. */
function parseDeckSize(v: unknown): SlideSizeEmu | undefined {
  if (!Array.isArray(v) || v.length !== 2) return undefined
  const [w, h] = v.map((n) => (typeof n === 'number' ? Math.round(n * EMU_PER_PX_96) : NaN))
  return validSlideSize({ cx: w, cy: h })
}

function rawPagesOf(parsed: unknown): unknown[] | null {
  if (Array.isArray(parsed)) return parsed
  if (!parsed || typeof parsed !== 'object') return null
  if (Array.isArray((parsed as { pages?: unknown }).pages)) {
    return (parsed as { pages: unknown[] }).pages
  }
  return 'elements' in parsed ? [parsed] : null
}

/** A page with its style names resolved against `style`, what could not be resolved carried to the parser. */
export function applyDeckStyle(page: unknown, style: DeckStyle | undefined): unknown {
  if (!style) return page
  const resolved = resolvePageStyles(page, style)
  if (resolved.warnings.length === 0) return resolved.page
  return { ...(resolved.page as object), [PAGE_WARNINGS_KEY]: resolved.warnings }
}

function styleOf(v: unknown): DeckStyle | undefined {
  if (!v || typeof v !== 'object') return undefined
  const parsed = parseDeckStyle(JSON.stringify(v))
  return parsed.ok ? parsed.style : undefined
}

/** Font names settled onto families the machine has, where the page is resolved with its style. */
export interface FontSettling {
  style(style: DeckStyle): DeckStyle
  /** A family a page writes; `body` is the body font of the style the page is resolved with */
  family(name: string, body?: string): string
}

/** Every `"font"` of a page whose style names are resolved; the page as given when none changes. */
function settlePageFonts(page: unknown, fonts: FontSettling, body?: string): unknown {
  const walk = (v: unknown): unknown => {
    if (Array.isArray(v)) {
      const out = v.map(walk)
      return out.every((x, i) => x === v[i]) ? v : out
    }
    if (!v || typeof v !== 'object') return v
    let changed = false
    const out: Record<string, unknown> = {}
    for (const [k, value] of Object.entries(v)) {
      // a style the page carries has been resolved onto it already
      const next =
        k === 'font' && typeof value === 'string'
          ? fonts.family(value, body)
          : k === 'style'
            ? value
            : walk(value)
      if (next !== value) changed = true
      out[k] = next
    }
    return changed ? out : v
  }
  return walk(page)
}

/**
 * The deck spec text made ready for the parser: style names resolved (against
 * a `"style"` object the deck or a page carries, or the one passed in), then
 * every page's layout containers expanded. Returned as given when it uses
 * neither or does not parse, so parseDeckSpec still reports what is wrong
 * with it.
 */
export async function expandDeckLayout(
  raw: string,
  env: Pick<LayoutEnv, 'fontMetrics'> & {
    style?: DeckStyle
    fonts?: FontSettling
    /** The canvas of the deck the pages belong to, `[width, height]` in px: it replaces a size the spec names */
    canvas?: readonly [number, number]
  } = {},
): Promise<string> {
  if (typeof raw !== 'string') return raw
  if (!env.style && !env.fonts && !env.canvas && !/"(row|column|style|textStyle|fit)"/.test(raw))
    return raw
  const result = parseLenientJson(raw)
  if (!result.ok) return raw
  const parsed = result.value
  const pages = rawPagesOf(parsed)
  if (!pages) return raw
  const size = env.canvas
    ? parseDeckSize([...env.canvas])
    : Array.isArray(parsed)
      ? undefined
      : parseDeckSize((parsed as { size?: unknown }).size)
  const canvas = size ? canvasForSlideSize(size) : { w: SPEC_CANVAS_W, h: SPEC_CANVAS_H }
  const deckStyle =
    (Array.isArray(parsed) ? undefined : styleOf((parsed as { style?: unknown }).style)) ??
    env.style
  const expanded: unknown[] = []
  for (const page of pages) {
    const written = styleOf((page as { style?: unknown } | null)?.style) ?? deckStyle
    const style = written && env.fonts ? env.fonts.style(written) : written
    const resolved = applyDeckStyle(page, style)
    const styled = env.fonts ? settlePageFonts(resolved, env.fonts, style?.fonts.body) : resolved
    expanded.push(
      await expandPageLayout(styled, {
        fontMetrics: env.fontMetrics,
        canvasW: canvas.w,
        canvasH: canvas.h,
        ...(size ? { slideSize: size } : {}),
      }),
    )
  }
  if (env.canvas) {
    const deck = !Array.isArray(parsed) && 'pages' in (parsed as object) ? (parsed as object) : {}
    return JSON.stringify({ ...deck, size: env.canvas, pages: expanded })
  }
  if (expanded.every((page, i) => page === pages[i])) return raw
  if (Array.isArray(parsed)) return JSON.stringify(expanded)
  return JSON.stringify(
    'pages' in (parsed as object) ? { ...(parsed as object), pages: expanded } : expanded[0],
  )
}

export interface DeckPageIssue {
  /** 0-based page index in the input */
  page: number
  error?: string
  warnings?: string[]
}

/**
 * Accepts `{ "pages": [...] }`, a bare array of page objects, or a single page
 * object. Pages that fail validation are dropped and reported; the deck fails
 * only when no page survives.
 */
export function parseDeckSpec(
  raw: string,
  opts: ParseSpecOptions = {},
):
  | { ok: true; spec: DeckSpec; issues: DeckPageIssue[]; names: string[][] }
  | { ok: false; error: string } {
  const limit = opts.localImages ? MAX_LOCAL_DECK_SPEC_RAW_CHARS : MAX_DECK_SPEC_RAW_CHARS
  if (typeof raw !== 'string' || raw.length > limit) {
    return { ok: false, error: `deck spec too large (limit ${limit} chars)` }
  }
  const result = parseLenientJson(raw)
  if (!result.ok) return { ok: false, error: `invalid JSON: ${result.error}` }
  const parsed = result.value
  const rawPages = rawPagesOf(parsed)
  if (!rawPages) {
    return {
      ok: false,
      error: 'expected { "pages": [ { "background", "elements": [...] }, ... ] }',
    }
  }
  if (rawPages.length === 0) return { ok: false, error: 'the "pages" array is empty' }
  if (rawPages.length > MAX_DECK_PAGES) {
    return {
      ok: false,
      error: `too many pages (${rawPages.length}; the limit is ${MAX_DECK_PAGES})`,
    }
  }
  const pages: PageSpec[] = []
  const names: string[][] = []
  const issues: DeckPageIssue[] = []
  const size = Array.isArray(parsed)
    ? undefined
    : parseDeckSize((parsed as { size?: unknown }).size)
  const canvas = size ? canvasForSlideSize(size) : { w: SPEC_CANVAS_W, h: SPEC_CANVAS_H }
  for (const [i, page] of rawPages.entries()) {
    const r = parsePageSpecObject(page, canvas.w, canvas.h, opts)
    if (!r.ok) {
      issues.push({ page: i, error: r.error })
      continue
    }
    if (r.warnings.length) issues.push({ page: i, warnings: r.warnings })
    pages.push(r.spec)
    names.push(r.names)
  }
  if (pages.length === 0) {
    return {
      ok: false,
      error: `no valid pages (${issues.map((i) => `page ${i.page}: ${i.error}`).join('; ')})`,
    }
  }
  return { ok: true, spec: { pages, ...(size ? { size } : {}) }, issues, names }
}

export interface BuildDeckResult {
  bytes: Uint8Array
  /** Image sources that could not be loaded, per 0-based page */
  imageFailures: { page: number; url: string }[]
  /** Images that landed but lost most of the picture to the cover crop, per 0-based page */
  imageWarnings: { page: number; message: string }[]
}

/** `autofit`: text boxes grow with their text once the deck is edited, as on a page the app lands. `onPage`: each page as built on its own, before the deck is put together. */
export async function buildDeckPptx(
  spec: DeckSpec,
  deps: BuildPageDeps,
  opts: { autofit?: boolean; onPage?: (index: number, bytes: Uint8Array) => Promise<void> } = {},
): Promise<BuildDeckResult> {
  const imageFailures: BuildDeckResult['imageFailures'] = []
  const imageWarnings: BuildDeckResult['imageWarnings'] = []
  const pages: Uint8Array[] = []
  for (const [i, page] of spec.pages.entries()) {
    const r = await buildPagePptx(
      page,
      deps,
      spec.size ? canvasForSlideSize(spec.size).w : SPEC_CANVAS_W,
      spec.size,
    )
    pages.push(r.bytes)
    await opts.onPage?.(i, r.bytes)
    for (const url of r.imageFailures) imageFailures.push({ page: i, url })
    for (const message of r.imageWarnings) imageWarnings.push({ page: i, message })
  }
  const base = await openPptx(pages[0]!)
  for (const one of pages.slice(1)) await mergeSlideFromPptx(base, one)
  for (const s of base.deck.slides) {
    promoteSlideBackground(s, base.deck.size)
    if (opts.autofit) autofitGeneratedTextBoxes(s)
  }
  return { bytes: await savePptx(base), imageFailures, imageWarnings }
}
