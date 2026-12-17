import {
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { isAbsolute, join, resolve } from 'node:path'
import { z } from 'zod'
import { parseDeckStyle } from '@genoffice/pipelines/slides'
import { applyPagePatch } from '@genoffice/pipelines/slides/page-patch'
import { assertAllowed } from '../fs'
import { normQuery } from '../formats/deck-images'
import { CliError, EXIT, toJsonError, type JsonError, type JsonOk } from '../result'
import { MAX_IMAGE_BYTES, MAX_IMAGES, runJson, type McpContext, type Outcome } from './run'
import type { ZodShape } from './tools'

/**
 * The staged deck flow as tools. The deck directory is the state: style.json,
 * outline.json and pages/NN.json are exactly what `genoffice slides check` and
 * `genoffice create --spec <dir>` read, so a deck started here can be finished
 * from the command line and vice versa. Each tool refuses to run before the
 * stage it depends on exists, pages are written in outline order, and a page
 * that fails its check, or has more defects than the one it would replace,
 * never replaces the file on disk.
 */
export interface DeckTool {
  name: string
  description: string
  shape: ZodShape
  readOnly?: boolean
  /** The PNGs the result names come back as image content */
  images?: boolean
  /** The call reaches a cloud provider */
  openWorld?: boolean
  run(args: Record<string, unknown>, ctx: McpContext): Promise<Outcome>
}

/** Path policy errors from the deck tools come back as the same JSON error a command would print. */
export async function runDeckTool(
  tool: DeckTool,
  args: Record<string, unknown>,
  ctx: McpContext,
): Promise<Outcome> {
  try {
    return await tool.run(args, ctx)
  } catch (err) {
    const error =
      err instanceof CliError
        ? err
        : new CliError(EXIT.conversion, err instanceof Error ? err.message : String(err))
    return { error: toJsonError('deck', error) }
  }
}

const jsonObject = z.record(z.string(), z.unknown())

const CHANGES = z
  .array(z.object({ element: z.string(), set: jsonObject }))
  .optional()
  .describe(
    'instead of page: fields to replace, [{ "element": "3.1" as `fix` names it, "set": { "y": 420 } }]',
  )

const DIR = z
  .string()
  .describe(
    'the deck folder (created if missing); style.json, outline.json, pages/ and deck.pptx live here',
  )

export const DECK_TOOLS: DeckTool[] = [
  {
    name: 'deck_start',
    description:
      'Stage 1 of a staged deck, for a longer or design-sensitive presentation a person will present (a short deck of up to about 5 slides with concrete content is one create_pptx call instead): write the deck style and the outline. First read guide("slides", "design"), guide("slides", "spec") and capabilities (fonts for the style). Call once per deck, before any deck_page. Fix every outline error it reports (call again with the corrected outline) before writing pages. The result lists the pages to write, one deck_page call each.',
    shape: {
      dir: DIR,
      style: z
        .union([jsonObject, z.string()])
        .describe(
          'style.json: the deck style object { "colors", "fonts", "text", "boxes", "language" } (format and guidance: guide slides design); pages name its text styles, box styles and colors and are checked against its colors',
        ),
      outline: jsonObject.describe(
        'the outline object: { "core_hook", "pages": [{ "title", "type": cover|content|data|closing, "layout", "brief" with the real figures, "image_queries": [] }] } (format: guide slides spec)',
      ),
    },
    async run(args, ctx) {
      const dir = deckDir(args.dir, ctx)
      mkdirSync(join(dir, 'pages'), { recursive: true })
      const style = deckStyleFile(args.style)
      if (!style.ok) return fail('invalid_argument', `style: ${style.error}`)
      writeFileSync(join(dir, style.name), style.text)
      const check = await writeOutline(dir, args.outline, ctx)
      if (check.error) return check
      const caps = await runJson(['capabilities'], ctx)
      const unread = await unreadGuides(ctx)
      const pages = outlinePages(dir)
      const planned =
        (args.outline as { pages?: { image_queries?: unknown; image_prompts?: unknown }[] })
          .pages ?? []
      const photos = planned.some(
        (p) =>
          (Array.isArray(p?.image_queries) &&
            p.image_queries.some(
              (q) => typeof q === 'string' && q.trim() && !/^https?:/i.test(q),
            )) ||
          (Array.isArray(p?.image_prompts) && p.image_prompts.length > 0),
      )
      return {
        ok: {
          ...check.ok,
          detail: {
            ...check.ok.detail,
            deck: dir,
            pages: pages.map((title, index) => ({ index, title, file: pageFile(dir, index) })),
            ...(unread
              ? {
                  guides: unread,
                  guides_note:
                    'this style and outline were written before these guides were read: check both against them and call deck_start again with what changes',
                }
              : {}),
            capabilities: caps.ok?.detail ?? caps.error?.message ?? null,
            next: `${photos ? 'find the photos the outline plans with deck_images, then ' : ''}write page 0 ("${pages[0] ?? ''}") with deck_page; one page per call, in order, re-reading ${style.name} and the page's outline entry each time`,
          },
        },
      }
    },
  },
  {
    name: 'deck_images',
    description:
      'The photos the outline plans, before its pages are written: each image query is searched once, the results are saved in <dir>/assets, and a contact sheet per query comes back. Look at each sheet, then answer for its page with `pick` (none fit: one more search): `suggested` is then its picture, one no other page has. image_prompts pictures are generated when configured. Needs image search (capabilities). index: one page.',
    images: true,
    openWorld: true,
    shape: {
      dir: DIR,
      index: z.number().int().nonnegative().optional().describe('0-based page index'),
      query: z.string().optional().describe("with index: that query's sheet"),
      pick: z
        .string()
        .optional()
        .describe(
          'with index: the candidates that fit, closest first ("3, 1"), or "none: <plainer words>"',
        ),
    },
    async run(args, ctx) {
      const dir = deckDir(args.dir, ctx)
      const started = requireOutline(dir)
      if (started) return started
      const argv = ['slides', 'images', join(dir, 'outline.json')]
      if (args.index !== undefined) argv.push('--page', String(args.index))
      if (typeof args.pick === 'string') {
        argv.push('--pick', args.pick)
        if (typeof args.query === 'string') argv.push('--query', args.query)
      }
      const found = await runJson(argv, ctx)
      return found.ok
        ? {
            ok: withSheetsThatFit(
              found.ok,
              typeof args.query === 'string' ? args.query : undefined,
            ),
          }
        : found
    },
  },
  {
    name: 'deck_page',
    description:
      'Stage 2: one page spec for outline entry `index`, checked against that entry and the deck style before it is kept; a page that fails the check is not written. Exactly one page per call, in outline order (the next missing page, or an earlier one to rewrite). The result of a kept page lists what to correct (`fix`, elements named by their index in `elements`), the text boxes the builder grew (`measured`), and outline and off-palette findings; `advice` needs no rewrite. Correct `fix` by calling again with the same index, once (a rewrite with more to fix is not kept): by `changes` or `page`; then the next page. Refuses to run before deck_start.',
    shape: {
      dir: DIR,
      index: z.number().int().nonnegative().describe('0-based outline page index'),
      page: jsonObject
        .optional()
        .describe(
          'the one-page spec object { "title", "type", "layout", "elements": [...] } echoing the outline entry\'s title, type and layout (format: guide slides spec)',
        ),
      changes: CHANGES,
    },
    async run(args, ctx) {
      const dir = deckDir(args.dir, ctx)
      const started = requireOutline(dir)
      if (started) return started
      const pages = outlinePages(dir)
      const index = Number(args.index)
      const range = pageInRange(index, pages.length)
      if (range) return range
      const before = missingPages(dir, pages.length)
      const next = before[0]
      if (next !== undefined && index > next) {
        return fail(
          'invalid_argument',
          `page ${index} comes after missing page ${next}; pages are written in outline order`,
          { missing_pages: before },
          `write page ${next} ("${pages[next] ?? ''}") first`,
        )
      }
      const page = pageToWrite(dir, index, args)
      if (!page.ok) return page.outcome
      const check = await checkPending(dir, index, page.page, ctx)
      const missing = missingPages(dir, pages.length)
      const progress = {
        deck: dir,
        page: index,
        file: pageFile(dir, index),
        missing_pages: missing,
      }
      if (check.error) {
        return {
          error: {
            ...check.error,
            detail: { ...check.error.detail, ...progress, kept: false },
            suggestion:
              check.error.suggestion ?? 'fix the page and call deck_page again with the same index',
          },
        }
      }
      const onward = missing.length
        ? `write page ${missing[0]} ("${pages[missing[0]!] ?? ''}") with deck_page`
        : 'every page has a file: build with deck_build'
      const then =
        fixCount(check.ok) > 0
          ? (readState(dir).writes[index] ?? 0) > 1
            ? `page ${index} has had its correction and stays as it is; ${onward}`
            : `correct what \`fix\` lists by calling deck_page with index ${index} again, once (changes for a few elements, page for more); then ${onward}`
          : onward
      return { ok: { ...check.ok, detail: { ...check.ok.detail, ...progress, next: then } } }
    },
  },
  {
    name: 'deck_build',
    description:
      'Stage 3: build the .pptx from the checked pages. Refuses while an outline page has no file or a page disagrees with its entry. Then look at the result with slides_render and slides_audit; fix a page that shows a defect with deck_replace, once for a page.',
    shape: {
      dir: DIR,
      out: z
        .string()
        .optional()
        .describe('output .pptx path (default: <dir>/deck.pptx, overwritten on rebuild)'),
    },
    async run(args, ctx) {
      const dir = deckDir(args.dir, ctx)
      const started = requireOutline(dir)
      if (started) return started
      const missing = missingPages(dir, outlinePages(dir).length)
      if (missing.length) {
        return fail(
          'missing_argument',
          `pages ${missing.join(', ')} have no file yet`,
          { missing_pages: missing },
          'write them with deck_page before building',
        )
      }
      const out = args.out
        ? assertAllowed(resolvePath(String(args.out), ctx), ctx.env, 'write')
        : join(dir, 'deck.pptx')
      const argv = [
        'create',
        '--type',
        'pptx',
        '--spec',
        join(dir, 'pages'),
        '--outline',
        join(dir, 'outline.json'),
        '--out',
        out,
      ]
      if (!args.out) argv.push('--force')
      const built = await runJson(argv, ctx)
      if (built.error) return built
      return {
        ok: {
          ...built.ok,
          detail: {
            ...built.ok.detail,
            deck: dir,
            next: `slides_render ${out} to look at every page, slides_audit for geometry; deck_replace rebuilds one page from a corrected spec`,
          },
        },
      }
    },
  },
  {
    name: 'deck_replace',
    description:
      'Fix round: rewrite one page spec (`page`, or `changes`), check it against its outline entry and the deck style, and rebuild only that slide of the built deck; the other slides keep their ids and content. When the check fails or it has more to fix, the previous page file and the deck stay as they were.',
    shape: {
      dir: DIR,
      index: z.number().int().nonnegative().describe('0-based page (slide) to rebuild'),
      page: jsonObject.optional().describe('the corrected one-page spec object'),
      changes: CHANGES,
      pptx: z.string().optional().describe('the built deck (default: <dir>/deck.pptx)'),
    },
    async run(args, ctx) {
      const dir = deckDir(args.dir, ctx)
      const started = requireOutline(dir)
      if (started) return started
      const pages = outlinePages(dir)
      const index = Number(args.index)
      const range = pageInRange(index, pages.length)
      if (range) return range
      const pptx = args.pptx
        ? assertAllowed(resolvePath(String(args.pptx), ctx), ctx.env, 'read')
        : join(dir, 'deck.pptx')
      if (!existsSync(pptx)) {
        return fail('file_not_found', `no built deck at ${pptx}`, undefined, 'run deck_build first')
      }
      const page = pageToWrite(dir, index, args)
      if (!page.ok) return page.outcome
      const check = await checkPending(dir, index, page.page, ctx)
      if (check.error) {
        return { error: { ...check.error, detail: { ...check.error.detail, kept: false } } }
      }
      const replaced = await runJson(
        ['slides', 'replace', pptx, '--slide', String(index), '--spec', pageFile(dir, index)],
        ctx,
      )
      if (replaced.error) return replaced
      return {
        ok: {
          ...replaced.ok,
          detail: {
            ...replaced.ok.detail,
            check: check.ok.detail,
            next: `slides_render ${pptx} with slide ${index} to confirm`,
          },
        },
      }
    },
  },
]

/** The page a call writes: the one it carries, or the one on disk with the call's changes applied. */
function pageToWrite(
  dir: string,
  index: number,
  args: Record<string, unknown>,
): { ok: true; page: unknown } | { ok: false; outcome: Outcome } {
  const refuse = (message: string, suggestion: string) => ({
    ok: false as const,
    outcome: fail('invalid_argument', message, undefined, suggestion),
  })
  if ((args.page === undefined) === (args.changes === undefined))
    return refuse(
      'give exactly one of page or changes',
      'page writes the page, changes corrects it',
    )
  if (args.page !== undefined) return { ok: true, page: args.page }
  const file = pageFile(dir, index)
  if (!existsSync(file))
    return refuse(`page ${index} has no file to change`, 'write it first, with page')
  const patched = applyPagePatch(
    readFileSync(file, 'utf-8'),
    JSON.stringify({ changes: args.changes }),
  )
  if (!patched.ok)
    return refuse(
      `changes: ${patched.error}`,
      'name elements as `fix` does ("3", "3.1") and set fields of that element; the page on disk is unchanged',
    )
  return { ok: true, page: JSON.parse(patched.spec) as unknown }
}

/**
 * The page is checked from a `.pending` file beside the real one (so
 * `slides check` finds outline.json and style.json as usual) and only renamed
 * into place when it passes; a failing spec leaves the previous file alone,
 * and so does one with more to fix than the page it would replace, which is
 * checked as it is on disk now. An equal count is kept: a rewrite may change
 * the content and not the defects.
 */
async function checkPending(
  dir: string,
  index: number,
  page: unknown,
  ctx: McpContext,
): Promise<Outcome> {
  const file = pageFile(dir, index)
  const pending = `${file}.pending`
  const checkFile = (path: string) =>
    runJson(['slides', 'check', path, '--page', String(index)], ctx)
  // a page on disk that no longer passes its check is not one to keep
  const onDisk = existsSync(file) ? (await checkFile(file)).ok : undefined
  writeFileSync(pending, JSON.stringify(page, null, 2))
  try {
    const check = await checkFile(pending)
    if (!check.ok) return check
    const defects = fixCount(check.ok)
    if (onDisk && defects > fixCount(onDisk)) {
      return fail(
        'invalid_argument',
        `page ${index} not kept: ${defects} defect(s) to fix, the page on disk has ${fixCount(onDisk)}`,
        { ...check.ok.detail, defects_on_disk: fixCount(onDisk) },
        'the page on disk is unchanged; correct what `fix` lists and call again with the same index',
      )
    }
    renameSync(pending, file)
    const state = readState(dir)
    state.writes[index] = (onDisk ? (state.writes[index] ?? 1) : 0) + 1
    writeFileSync(stateFile(dir), JSON.stringify(state))
    return check
  } finally {
    rmSync(pending, { force: true })
  }
}

/**
 * The style as the file to write: the object (or its JSON as a string) is style.json and has to
 * read as a deck style; prose is the style.md sheet clients of earlier versions send.
 */
function deckStyleFile(
  raw: unknown,
): { ok: true; name: string; text: string } | { ok: false; error: string } {
  if (typeof raw === 'string' && !raw.trimStart().startsWith('{'))
    return { ok: true, name: 'style.md', text: raw }
  const text = typeof raw === 'string' ? raw : JSON.stringify(raw, null, 2)
  const parsed = parseDeckStyle(text)
  return parsed.ok ? { ok: true, name: 'style.json', text } : { ok: false, error: parsed.error }
}

interface ImagesPage {
  page: number
  queries: { query: string; sheet?: string }[]
}

interface Sheet {
  page: number
  query: string
  path: string
}

const sameQuery = (a: string, b: string) => normQuery(a) === normQuery(b)

/**
 * The contact sheets a result can carry as images, in page order and whole
 * pages while they fit, each named in `attached` in the order it is attached;
 * the sheets left out are named too, so none goes missing or is taken for
 * another. `query` keeps one sheet of a page.
 */
export function withSheetsThatFit(ok: JsonOk, query?: string): JsonOk {
  const pages = (ok.detail?.pages as ImagesPage[] | undefined) ?? []
  const attached: Sheet[] = []
  const left: Sheet[] = []
  let bytes = 0
  const fits = (size: number, count: number): boolean =>
    attached.length + count <= MAX_IMAGES && bytes + size <= MAX_IMAGE_BYTES
  for (const p of pages) {
    const sheets = p.queries.flatMap((q) =>
      q.sheet && existsSync(q.sheet) && (query === undefined || sameQuery(q.query, query))
        ? [{ page: p.page, query: q.query, path: q.sheet }]
        : [],
    )
    if (sheets.length === 0) continue
    const sizes = sheets.map((s) => statSync(s.path).size)
    const whole =
      left.length === 0 &&
      fits(
        sizes.reduce((sum, size) => sum + size, 0),
        sheets.length,
      )
    // a page too large to attach whole would never come back, asked for alone or not
    const first = attached.length === 0 && left.length === 0
    sheets.forEach((sheet, i) => {
      if (whole || (first && fits(sizes[i], 1))) {
        bytes += sizes[i]
        attached.push(sheet)
      } else left.push(sheet)
    })
  }
  return {
    ...ok,
    detail: {
      ...ok.detail,
      previews: attached.map((s) => ({ path: s.path })),
      attached: attached.map(({ page, query }) => ({ page, query })),
      ...(left.length
        ? {
            not_attached: left,
            not_attached_note:
              'these sheets are on disk but not attached: call deck_images with index for a page, and with query as well for one sheet of a page that does not fit whole',
          }
        : {}),
    },
  }
}

interface DeckState {
  /** By outline index: how often the page was written here, which only words the next step */
  writes: Record<number, number>
}

function fixCount(ok: JsonOk): number {
  const fix = ok.detail?.fix
  return Array.isArray(fix) ? fix.length : 0
}

function stateFile(dir: string): string {
  return join(dir, '.deck-state.json')
}

function readState(dir: string): DeckState {
  try {
    const raw = JSON.parse(readFileSync(stateFile(dir), 'utf-8')) as Partial<DeckState>
    return { writes: raw.writes && typeof raw.writes === 'object' ? raw.writes : {} }
  } catch {
    return { writes: {} }
  }
}

/** An outline that fails its check does not replace the one the pages on disk were written for. */
async function writeOutline(dir: string, outline: unknown, ctx: McpContext): Promise<Outcome> {
  const pending = join(dir, 'outline.json.pending')
  const named = (text: string) => text.replace('outline.json.pending', 'outline.json')
  writeFileSync(pending, JSON.stringify(outline, null, 2))
  try {
    const check = await runJson(['slides', 'check', pending], ctx)
    if (!check.ok) return { error: { ...check.error, message: named(check.error.message) } }
    renameSync(pending, join(dir, 'outline.json'))
    return { ok: { ...check.ok, summary: named(check.ok.summary) } }
  } finally {
    rmSync(pending, { force: true })
  }
}

/** The design and spec guides this session has not been given yet; they are marked as given. */
async function unreadGuides(ctx: McpContext): Promise<Record<string, string> | null> {
  const out: Record<string, string> = {}
  for (const topic of ['design', 'spec']) {
    if (ctx.guidesRead.has(topic)) continue
    const r = await runJson(['guide', 'slides', topic], ctx)
    if (!r.ok) continue
    out[topic] = r.ok.summary
    ctx.guidesRead.add(topic)
  }
  return Object.keys(out).length ? out : null
}

function resolvePath(path: string, ctx: McpContext): string {
  return isAbsolute(path) ? path : resolve(ctx.cwd, path)
}

/** The deck folder, inside GENOFFICE_ALLOWED_ROOTS when that is set: everything the tools write lives under it. */
function deckDir(raw: unknown, ctx: McpContext): string {
  return assertAllowed(resolvePath(String(raw), ctx), ctx.env, 'write')
}

function pageFile(dir: string, index: number): string {
  return join(dir, 'pages', `${String(index + 1).padStart(2, '0')}.json`)
}

function pageInRange(index: number, count: number): Outcome | null {
  if (index < count) return null
  return fail('out_of_range', `the outline has ${count} pages; index ${index} has no entry`, {
    valid_range: [0, count - 1],
  })
}

function outlinePages(dir: string): string[] {
  try {
    const raw = JSON.parse(readFileSync(join(dir, 'outline.json'), 'utf-8')) as {
      pages?: { title?: unknown }[]
    }
    return (raw.pages ?? []).map((p) => (typeof p?.title === 'string' ? p.title : ''))
  } catch {
    return []
  }
}

/** Outline indexes whose page file is missing; extra files beyond the outline are the build's problem. */
function missingPages(dir: string, count: number): number[] {
  const present = new Set(
    existsSync(join(dir, 'pages'))
      ? readdirSync(join(dir, 'pages')).filter((f) => f.endsWith('.json'))
      : [],
  )
  const missing: number[] = []
  for (let i = 0; i < count; i++) {
    if (!present.has(`${String(i + 1).padStart(2, '0')}.json`)) missing.push(i)
  }
  return missing
}

function requireOutline(dir: string): Outcome | null {
  if (existsSync(join(dir, 'outline.json'))) return null
  return fail(
    'missing_argument',
    `${dir} has no outline.json`,
    undefined,
    'call deck_start with the deck style and the outline first',
  )
}

function fail(
  reason: JsonError['error'],
  message: string,
  detail?: Record<string, unknown>,
  suggestion?: string,
): Outcome {
  return {
    error: {
      status: 'error',
      command: 'deck',
      code: 1,
      error: reason,
      message,
      ...(suggestion ? { suggestion } : {}),
      ...(detail ? { detail } : {}),
    },
  }
}
