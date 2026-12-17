import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs'
import { basename, extname, join, resolve } from 'node:path'
import {
  auditDeck,
  buildDeckPptx,
  expandDeckLayout,
  parseDeckStyle,
  checkPageAgainstOutline,
  offPaletteColors,
  parseDeckSpec,
  parseOutline,
  reviewBuiltPage,
  stylePalette,
  type BuildPageDeps,
  type DeckAuditPage,
  type DeckOutline,
  type DeckPageIssue,
  type OutlineIssue,
  type PageSpec,
} from '@genoffice/pipelines/slides'
import {
  deleteSlide,
  mergeSlideFromPptx,
  moveSlide,
  promoteSlideBackground,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { extract } from '@genoffice/pdf2docx'
import { assertAllowed, type PathContext } from '../fs'
import { CliError, EXIT, type ErrorHints } from '../result'

const INVALID: ErrorHints = { reason: 'invalid_argument' }
import { imageSize } from './image-size'
import { InstalledFontMetrics } from './installed-font-metrics'
import { readImageSource } from './image-source'
import { loadPdfium } from './pdf'

/** Installed families are measured in their own font, as in the app; the rest by heuristic glyph widths. */
const metrics = new InstalledFontMetrics()

/**
 * What the expansion before the parser works with: the metrics, and the deck
 * style when a `style.json` sits beside the spec or one folder up, so pages can
 * refer to its text styles, box styles and colors by name.
 */
function layoutEnv(dir: string | undefined, ctx: PathContext) {
  const file =
    dir === undefined
      ? undefined
      : [join(dir, 'style.json'), join(dir, '..', 'style.json')].find(
          (p) => existsSync(p) && statSync(p).isFile(),
        )
  if (!file) return { fontMetrics: metrics }
  const parsed = parseDeckStyle(
    readFileSync(assertAllowed(resolve(file), ctx.env, 'read'), 'utf-8'),
  )
  if (!parsed.ok) {
    throw new CliError(EXIT.usage, `${basename(file)}: ${parsed.error}`, undefined, INVALID)
  }
  return { fontMetrics: metrics, style: parsed.style }
}

export interface BuiltDeck {
  bytes: Uint8Array
  pages: number
  issues: DeckPageIssue[]
  imageFailures: { page: number; url: string }[]
}

function specDeps(ctx: PathContext, specDir?: string): BuildPageDeps {
  return {
    fetchImage: async (url) => {
      const r = await readImageSource(url, ctx, specDir)
      return r ? { bytes: r.bytes, ext: r.ext } : null
    },
    imageDims: (bytes) => {
      const s = imageSize(bytes)
      return s ? { width: s.width, height: s.height } : null
    },
    fontMetrics: metrics,
  }
}

/**
 * Deck spec JSON → pptx bytes. Image sources are local paths (relative to the
 * current directory, then to the spec file's folder), data: URLs or http(s) URLs.
 */
export async function buildDeckFromSpec(
  text: string,
  source: string,
  ctx: PathContext,
  specDir?: string,
): Promise<BuiltDeck> {
  const parsed = parseDeckSpec(await expandDeckLayout(text, layoutEnv(specDir, ctx)), {
    localImages: true,
  })
  if (!parsed.ok) throw new CliError(EXIT.usage, `${source}: ${parsed.error}`, undefined, INVALID)
  const built = await buildDeckPptx(parsed.spec, specDeps(ctx, specDir))
  return {
    bytes: built.bytes,
    pages: parsed.spec.pages.length,
    issues: withImageWarnings(parsed.issues, inputIndexed(built.imageWarnings, parsed.issues)),
    imageFailures: inputIndexed(built.imageFailures, parsed.issues),
  }
}

/** Build-time image warnings (heavy cover crops) join the page's parse warnings so one list names everything wrong with a page. */
function withImageWarnings(
  issues: DeckPageIssue[],
  imageWarnings: { page: number; message: string }[],
): DeckPageIssue[] {
  if (imageWarnings.length === 0) return issues
  const out = issues.map((i) => ({ ...i, ...(i.warnings ? { warnings: [...i.warnings] } : {}) }))
  for (const w of imageWarnings) {
    let issue = out.find((i) => i.page === w.page)
    if (!issue) {
      issue = { page: w.page }
      out.push(issue)
    }
    issue.warnings = [...(issue.warnings ?? []), w.message]
  }
  return out.sort((a, b) => a.page - b.page)
}

/**
 * The builder numbers only the pages that survived parsing; callers reason in
 * input page numbers (the ones `issues` use), so map the failures back.
 */
function inputIndexed<T extends { page: number }>(failures: T[], issues: DeckPageIssue[]): T[] {
  const dropped = new Set(issues.filter((i) => i.error).map((i) => i.page))
  const maxPage = Math.max(-1, ...failures.map((f) => f.page))
  const kept: number[] = []
  for (let i = 0; kept.length <= maxPage; i++) if (!dropped.has(i)) kept.push(i)
  return failures.map((f) => ({ ...f, page: kept[f.page] ?? f.page }))
}

/** The `*.json` page files of a spec directory in name order: one file is one slide; an outline kept in the same folder is not a page. */
export function listPageFiles(dir: string): string[] {
  return readdirSync(dir)
    .filter(
      (f) =>
        extname(f).toLowerCase() === '.json' &&
        !f.startsWith('.') &&
        f.toLowerCase() !== 'outline.json' &&
        f.toLowerCase() !== 'style.json',
    )
    .sort((a, b) => a.localeCompare(b, 'en', { numeric: true }))
    .map((f) => join(dir, f))
}

/**
 * The other files of the staged deck flow, looked up beside a page (or pages
 * folder) and one level up: `deck/pages/01.json` finds `deck/outline.json` and
 * `deck/style.json`.
 */
export interface StageFiles {
  outline?: string
  style?: string
}

export function findStageFiles(dir: string, ctx: PathContext): StageFiles {
  const find = (name: string) =>
    [join(dir, name), join(dir, '..', name)].find((p) => existsSync(p) && statSync(p).isFile())
  const out: StageFiles = {}
  const outline = find('outline.json')
  if (outline) out.outline = assertAllowed(resolve(outline), ctx.env, 'read')
  // style.md: the sheet decks made before style.json were written from
  const style = find('style.json') ?? find('style.md')
  if (style) out.style = assertAllowed(resolve(style), ctx.env, 'read')
  return out
}

/** What the page is checked against; the command layer resolves the files, this layer reads them. */
export interface StageContext {
  outline?: { file: string; outline: DeckOutline }
  style?: { file: string; palette: Set<string> }
  /** guidance when a stage file is missing */
  notes: string[]
}

export function stageContext(
  dir: string,
  ctx: PathContext,
  explicitOutline?: string,
): StageContext {
  const found = findStageFiles(dir, ctx)
  const outlineFile = explicitOutline ?? found.outline
  const out: StageContext = { notes: [] }
  if (outlineFile) out.outline = { file: outlineFile, outline: readOutline(outlineFile) }
  else {
    out.notes.push(
      'no outline.json beside the page files or one folder up: the staged flow writes deck/outline.json first and checks every page against it (genoffice guide slides design)',
    )
  }
  if (found.style) {
    out.style = { file: found.style, palette: stylePalette(readFileSync(found.style, 'utf-8')) }
    if (out.style.palette.size === 0) {
      out.notes.push(
        `${basename(found.style)} names no #RRGGBB colors, so the palette is not checked`,
      )
    }
  } else {
    out.notes.push(
      'no style.json beside the page files or one folder up: write the deck style (genoffice guide slides design) before the pages',
    )
  }
  return out
}

export interface StageFindings {
  outline: OutlineIssue[]
  offPalette: string[]
}

/** One parsed page against its outline entry and the style sheet's palette. */
export function stageFindings(
  raw: unknown,
  spec: PageSpec,
  page: number,
  stage: StageContext,
): StageFindings {
  const outline: OutlineIssue[] = []
  if (stage.outline) {
    const entry = stage.outline.outline.pages[page]
    if (entry) outline.push(...checkPageAgainstOutline(raw, spec, entry, page))
    else {
      outline.push({
        page,
        level: 'error',
        message: `no outline entry for page ${page} (the outline has ${stage.outline.outline.pages.length} pages)`,
      })
    }
  }
  return {
    outline,
    offPalette: stage.style ? offPaletteColors(spec, stage.style.palette) : [],
  }
}

export interface BuiltDeckFromDir extends BuiltDeck {
  files: string[]
  stage: StageContext
  /** outline findings (warnings only; errors abort the build) keyed by page file */
  outlineFindings: (OutlineIssue & { file: string })[]
  offPalette: { file: string; colors: string[] }[]
}

/**
 * A directory of single-page spec files → one pptx. The files are the unit an
 * agent writes and checks one at a time; issues name the file they came from.
 * Every file is checked against its outline entry; a disagreement aborts.
 */
export async function buildDeckFromDir(
  dir: string,
  ctx: PathContext,
  stage: StageContext,
): Promise<BuiltDeckFromDir> {
  const files = listPageFiles(dir)
  if (files.length === 0)
    throw new CliError(EXIT.usage, `${dir}: no page files (*.json)`, undefined, INVALID)
  const outline = stage.outline?.outline
  if (outline && outline.pages.length !== files.length) {
    throw new CliError(
      EXIT.usage,
      `${dir}: ${files.length} page file(s) for ${outline.pages.length} outline page(s); write every page before building`,
      { files: files.map((f) => basename(f)), outline_pages: outline.pages.map((p) => p.title) },
    )
  }
  const pages: unknown[] = []
  for (const file of files) {
    try {
      pages.push(JSON.parse(readFileSync(file, 'utf-8')))
    } catch (err) {
      throw new CliError(
        EXIT.usage,
        `${file}: invalid JSON (${(err as Error).message})`,
        undefined,
        { reason: 'invalid_json' },
      )
    }
  }
  const parsed = parseDeckSpec(
    await expandDeckLayout(JSON.stringify({ pages }), layoutEnv(dir, ctx)),
    { localImages: true },
  )
  if (!parsed.ok) throw new CliError(EXIT.usage, `${dir}: ${parsed.error}`, undefined, INVALID)
  const named = (i: number) => ({ file: basename(files[i]!) })

  const outlineFindings: BuiltDeckFromDir['outlineFindings'] = []
  const offPalette: BuiltDeckFromDir['offPalette'] = []
  const dropped = new Set(parsed.issues.filter((i) => i.error).map((i) => i.page))
  let kept = 0
  for (let i = 0; i < pages.length; i++) {
    if (dropped.has(i)) continue
    const f = stageFindings(pages[i], parsed.spec.pages[kept++]!, i, stage)
    outlineFindings.push(...f.outline.map((o) => ({ ...o, ...named(i) })))
    if (f.offPalette.length) offPalette.push({ ...named(i), colors: f.offPalette })
  }
  const badPages = new Set(outlineFindings.filter((o) => o.level === 'error').map((o) => o.file))
  if (badPages.size) {
    throw new CliError(
      EXIT.usage,
      `${dir}: ${badPages.size} page(s) disagree with ${basename(stage.outline!.file)}; fix the page files (or the outline) before building`,
      { outline: stage.outline!.file, findings: outlineFindings },
    )
  }

  const built = await buildDeckPptx(parsed.spec, specDeps(ctx, dir))
  const issues = withImageWarnings(parsed.issues, inputIndexed(built.imageWarnings, parsed.issues))
  return {
    bytes: built.bytes,
    pages: parsed.spec.pages.length,
    issues: issues.map((i) => ({ ...i, ...named(i.page) })),
    imageFailures: inputIndexed(built.imageFailures, parsed.issues).map((f) => ({
      ...f,
      ...named(f.page),
    })),
    files,
    stage,
    outlineFindings,
    offPalette,
  }
}

/** The position of a page file among its folder's page files: the slide it becomes. */
export function pageIndexOf(file: string): number {
  return listPageFiles(resolve(file, '..')).indexOf(resolve(file))
}

export function readOutline(path: string): DeckOutline {
  const r = parseOutline(readFileSync(path, 'utf-8'))
  if (!r.ok) throw new CliError(EXIT.usage, `${path}: ${r.error}`, undefined, INVALID)
  return r.outline
}

export interface PageCheck {
  warnings: string[]
  imageFailures: string[]
  /** Defects of the built page, elements named by their index in the page's own `elements` */
  audit: string[]
  /** Text boxes the builder grew, with the height their text needs */
  measured: string[]
  stage?: StageFindings
}

function parseOnePage(
  text: string,
  source: string,
  what: string,
): { raw: unknown; spec: PageSpec; warnings: string[]; names: string[] } {
  const parsed = parseDeckSpec(text, { localImages: true })
  if (!parsed.ok) throw new CliError(EXIT.usage, `${source}: ${parsed.error}`, undefined, INVALID)
  if (parsed.spec.pages.length !== 1) {
    throw new CliError(
      EXIT.usage,
      `${source}: ${what} one page object, not ${parsed.spec.pages.length}`,
    )
  }
  return {
    raw: JSON.parse(text) as unknown,
    spec: parsed.spec.pages[0]!,
    warnings: parsed.issues.flatMap((i) => i.warnings ?? []),
    names: parsed.names[0]!,
  }
}

/**
 * One page spec built on its own and reviewed the way the app reviews a page
 * it generated, so the defects read as the app's repair request states them;
 * with a stage context, also checked against its outline entry (`page`) and
 * the style sheet.
 */
export async function checkPageSpec(
  text: string,
  source: string,
  ctx: PathContext,
  stage?: { context: StageContext; page: number },
): Promise<PageCheck> {
  const one = parseOnePage(
    await expandDeckLayout(text, layoutEnv(dirnameOf(source), ctx)),
    source,
    'a page file holds exactly',
  )
  const built = await buildDeckPptx({ pages: [one.spec] }, specDeps(ctx, dirnameOf(source)))
  const review = await reviewBuiltPage(built.bytes, one.spec, { metrics, names: one.names })
  return {
    warnings: [...one.warnings, ...built.imageWarnings.map((w) => w.message)],
    imageFailures: built.imageFailures.map((f) => f.url),
    audit: review.issues,
    measured: review.notes,
    ...(stage ? { stage: stageFindings(one.raw, one.spec, stage.page, stage.context) } : {}),
  }
}

function dirnameOf(source: string): string | undefined {
  return source === 'stdin' ? undefined : resolve(source, '..')
}

/** Rebuild one page from its spec and put it where slide `index` was; the other slides are untouched. */
export async function replaceSlideFromSpec(
  opened: OpenedPptx,
  index: number,
  text: string,
  source: string,
  ctx: PathContext,
  stage?: StageContext,
): Promise<{ warnings: string[]; imageFailures: string[]; stage?: StageFindings }> {
  const one = parseOnePage(
    await expandDeckLayout(text, layoutEnv(dirnameOf(source), ctx)),
    source,
    'replace takes',
  )
  const findings = stage ? stageFindings(one.raw, one.spec, index, stage) : undefined
  const errors = findings?.outline.filter((o) => o.level === 'error') ?? []
  if (errors.length) {
    throw new CliError(
      EXIT.usage,
      `${source}: the page disagrees with ${basename(stage!.outline!.file)} pages[${index}]`,
      { outline: stage!.outline!.file, findings: findings!.outline },
    )
  }
  const built = await buildDeckPptx({ pages: [one.spec] }, specDeps(ctx, dirnameOf(source)))
  // the rebuilt page keeps the replaced slide's layout, not the last slide's (often a back cover)
  const merged = await mergeSlideFromPptx(opened, built.bytes, {
    layoutFrom: opened.deck.slides[index],
  })
  if (!merged) throw new CliError(EXIT.conversion, `${source}: the built page could not be merged`)
  promoteSlideBackground(merged, opened.deck.size)
  const last = opened.deck.slides.length - 1
  if (last !== index) moveSlide(opened, last, index)
  if (!deleteSlide(opened, index + 1)) {
    throw new CliError(EXIT.conversion, `could not remove the old slide ${index}`)
  }
  return {
    warnings: [...one.warnings, ...built.imageWarnings.map((w) => w.message)],
    imageFailures: built.imageFailures.map((f) => f.url),
    ...(findings ? { stage: findings } : {}),
  }
}

export function auditDeckBytes(bytes: Uint8Array, only?: number): Promise<DeckAuditPage[]> {
  return auditDeck(bytes, { metrics, ...(only === undefined ? {} : { only }) })
}

/**
 * JSON-ready form of a deck audit, shared by `slides audit` and `create --audit`:
 * one flattened issue list with durable ids, the same `suggest` setTransform op
 * the audit produces, and per-slide issue strings. Findings are advisory; only
 * `counts` needs gating.
 */
export function deckAuditDetail(pages: DeckAuditPage[]) {
  const flat = pages.flatMap((p) => p.findings.map((f) => ({ page: p, f })))
  const counts = { error: 0, warning: 0 }
  for (const { f } of flat) counts[f.level]++
  const issues = flat.map(({ page, f }, i) => ({
    id: `${f.level[0]!.toUpperCase()}${i + 1}`,
    code: f.code,
    level: f.level,
    path: `${page.id}/${f.el}`,
    slide: page.slide,
    el: f.el,
    ...(f.els ? { els: f.els } : {}),
    message: f.message,
    box: f.box,
    ...(f.overflowPx !== undefined ? { overflowPx: f.overflowPx } : {}),
    ...(f.distortion_pct !== undefined
      ? {
          expected_ratio: f.expected_ratio,
          actual_ratio: f.actual_ratio,
          distortion_pct: f.distortion_pct,
        }
      : {}),
    ...(f.suggest ? { suggest: f.suggest } : {}),
  }))
  return {
    counts,
    issues,
    slides: pages.map((p) => ({ slide: p.slide, id: p.id, issues: p.issues })),
  }
}

export interface RasterizedPage {
  index: number
  png: Uint8Array
  width: number
  height: number
}

/**
 * Each page of a PDF as PNG at `scale` × 72 dpi (2 = 144 dpi), handed to
 * `onPage` as soon as it is rendered and not kept (genoffice#2788): a caller
 * that writes the page out holds one page at a time, not the whole document.
 */
export async function forEachRasterizedPage(
  bytes: Uint8Array,
  scale: number,
  onPage: (page: RasterizedPage) => void,
  only?: number,
  range: { flag: string; oneBased: boolean } = { flag: 'slide', oneBased: false },
): Promise<void> {
  const m = await loadPdfium()
  extract.withPdfDocument(m, bytes, (doc) => {
    const count = m._FPDF_GetPageCount(doc)
    if (only !== undefined && (only < 0 || only >= count)) {
      const [lo, hi] = range.oneBased ? [1, count] : [0, count - 1]
      throw new CliError(
        EXIT.usage,
        `--${range.flag} out of range (${lo}-${hi})`,
        { valid_range: [lo, hi] },
        { reason: 'out_of_range', suggestion: `use a value between ${lo} and ${hi}` },
      )
    }
    for (let i = 0; i < count; i++) {
      if (only !== undefined && i !== only) continue
      const r = extract.renderPageByIndexPng(m, doc, i, scale)
      if (!r) throw new CliError(EXIT.conversion, `could not render page ${i + 1}`)
      onPage({ index: i, png: r.data, width: r.pixelWidth, height: r.pixelHeight })
    }
  })
}

/** Every page of a PDF as PNG at `scale` × 72 dpi (2 = 144 dpi). */
export async function rasterizePdf(
  bytes: Uint8Array,
  scale: number,
  only?: number,
  range: { flag: string; oneBased: boolean } = { flag: 'slide', oneBased: false },
): Promise<RasterizedPage[]> {
  const out: RasterizedPage[] = []
  await forEachRasterizedPage(bytes, scale, (page) => out.push(page), only, range)
  return out
}
