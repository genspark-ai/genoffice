import { fontsDetail } from '../formats/font-menu'
import { existsSync, readFileSync } from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'
import { imageGenerationAvailable } from '@genoffice/ai-provider'
import {
  generateImageTool,
  hasGskAuth,
  imageSearchTool,
  localMediaRoots,
  readAiSettingsFile,
} from '@genoffice/ai-search'
import { aiSettingsPath, prepareCloud } from '../cloud'
import {
  oneAtATime,
  PickError,
  resolveDeckImages,
  writeContactSheets,
} from '../formats/deck-images'
import { loadGeneratedImage } from './image'
import { resultCount } from './search'
import { flagBool, flagString } from '../args'
import {
  applyOps,
  describeDeck,
  listDeckComments,
  PREVIEW_CHARS,
  inlineLocalFiles,
  openDeck,
  parseOps,
  saveDeck,
} from '../formats/pptx'
import { previewChars } from '../preview'
import { assertAllowed, readInput, resolveInput, resolveOutput, writeOutput } from '../fs'
import { outputDirectory, parseScale, renderToPngs } from '../formats/render'
import {
  auditDeckBytes,
  checkPageSpec,
  deckAuditDetail,
  findStageFiles,
  pageIndexOf,
  readOutline,
  replaceSlideFromSpec,
  stageContext,
} from '../formats/slide-spec'
import {
  pictureLook,
  outlineRequest,
  pageRepairRequest,
  pageRequest,
  parseOutline,
  PROMPT_VERSION,
  styleRequest,
  type OutlineRequest,
  type PageRepairRequest,
  type PageRequest,
  type StyleRequest,
} from '@genoffice/pipelines/slides'
import { readOpsInput } from '../ops-input'
import type { TxnResult } from '@genoffice/pptx-ops'
import type { CommandContext, CommandDef } from '../registry'
import { CliError, EXIT, type CommandResult } from '../result'
import { txnDetail, txnFailure } from './txn'
import { BATCH_OPTIONS, batchCounts, batchMode, batchResult, failedBatch } from '../batch'
import type { OpFailure } from '../op-errors'
import { emuPer, isReadUnit, READ_UNITS, type ReadUnit } from '../length-units'

const DEFAULT_CANDIDATES = 5
const MAX_CANDIDATES = 6

export const slidesCommand: CommandDef = {
  name: 'slides',
  summary:
    'Read, edit, audit or render a .pptx with the ops and layout audit the in-app AI uses; check an outline or page spec; rebuild one slide from its spec; print a generation request as the app sends it.',
  usage:
    'slides <read|apply|audit|render|replace> <file.pptx> [options] | slides check <outline.json|page.json> | slides images <outline.json> [--page n] [--max n] [--out <dir>] | slides prompt <request.json> --stage <style|outline|page|repair>',
  options: [
    {
      name: 'slide',
      value: 'n',
      description: 'read/audit/render: only this 0-based slide; replace: the slide to rebuild',
    },
    {
      name: 'full',
      description: 'read: whole text and every table row instead of previews, plus speaker notes',
    },
    {
      name: 'layouts',
      description:
        'read: also list the deck layouts (name, index, placeholders) for addSlideWithLayout',
    },
    {
      name: 'comments',
      description:
        'read: list review comments (slide, slideId, authorId, idx, author, date, text); authorId and idx are what deleteComment takes',
    },
    {
      name: 'max-chars',
      value: 'n',
      description:
        'read: preview length per text element (default 300); clipped text ends in …(+n chars)',
    },
    {
      name: 'units',
      value: 'unit',
      description: `read: report box and slide size lengths in ${READ_UNITS.join(', ')} (default emu; px at 96 dpi)`,
    },
    { name: 'ops', value: 'file', description: 'apply: JSON ops file, or "-" for stdin' },
    { name: 'spec', value: 'file', description: 'replace: the one-page spec file to build' },
    {
      name: 'outline',
      value: 'file',
      description:
        'check <page.json> / replace: the outline the page is checked against (default: outline.json beside the page file or one folder up)',
    },
    { name: 'dry-run', description: 'apply: validate and print the plan without writing' },
    ...BATCH_OPTIONS,
    {
      name: 'isolation',
      value: 'mode',
      description: 'apply: atomic (default) or per_op (same as --best-effort)',
    },
    {
      name: 'out',
      value: 'path',
      description:
        'apply: write here instead of in place; images: the folder for the pictures (default: assets beside the outline)',
    },
    {
      name: 'max',
      value: 'n',
      description: `images: candidates per search (default ${DEFAULT_CANDIDATES}, at most ${MAX_CANDIDATES})`,
    },
    {
      name: 'pick',
      value: 'answer',
      description:
        'images, with --page: what you saw on a contact sheet. The candidates that fit the page, closest first ("3, 1"), or "none: <plainer words>" when every one shows something else: that search is made once and its sheet comes back. The page is then given a picture from the ones that fit',
    },
    {
      name: 'query',
      value: 'text',
      description:
        "images --pick: which of the page's searches the answer is for, when it has several",
    },
    {
      name: 'force',
      description:
        'apply: overwrite an existing --out file, or write while GenOffice has the file open',
    },
    {
      name: 'page',
      value: 'n',
      description:
        "check <page.json>: the 0-based outline entry the page is checked against (default: the file's position among its folder's page files); images: only this outline page's photos",
    },
    {
      name: 'stage',
      value: 'name',
      description:
        'prompt: which generation request the file holds: style, outline, page, or repair (a page request with the spec that built with defects, its issues and notes); prints its system and user text. A page or repair request may set "variant": "flat" for the prompt of a page written out without containers, style names or notes',
    },
    {
      name: 'scale',
      value: 'n',
      description: 'render: pixels per point (default 1 = 960x540 for a 16:9 deck; 2 doubles it)',
    },
  ],
  async run(args, ctx) {
    const [verb, file] = args.positionals
    switch (verb) {
      case 'read':
        return read(file, args, ctx)
      case 'apply':
        return apply(file, args, ctx)
      case 'audit':
        return audit(file, args, ctx)
      case 'render':
        return render(file, args, ctx)
      case 'check':
        return check(file, args, ctx)
      case 'replace':
        return replace(file, args, ctx)
      case 'images':
        return images(file, args, ctx)
      case 'prompt':
        return prompt(file, args, ctx)
      default:
        throw new CliError(
          EXIT.usage,
          'expected "slides read|apply|audit|render|replace <file.pptx>", "slides check <outline.json|page.json>", "slides images <outline.json>" or "slides prompt <request.json> --stage <style|outline|page|repair>"',
          undefined,
          {
            reason: verb === undefined ? 'missing_argument' : 'invalid_argument',
            suggestion: 'run `genoffice help slides`',
          },
        )
    }
  },
}

function slideFlag(args: Parameters<CommandDef['run']>[0], count: number): number | undefined {
  const index = slideFlagValue(args)
  if (index === undefined) return undefined
  if (index >= count) {
    throw new CliError(
      EXIT.usage,
      `--slide out of range (0-${count - 1})`,
      { valid_range: [0, count - 1] },
      { reason: 'out_of_range', suggestion: `use a 0-based index between 0 and ${count - 1}` },
    )
  }
  return index
}

/**
 * `--slide` as a 0-based index, before any file is opened: a malformed value
 * (a shell loop that pasted "2 03") is reported as such, not as a missing file
 * or an out-of-range slide.
 */
function slideFlagValue(args: Parameters<CommandDef['run']>[0]): number | undefined {
  const only = flagString(args, 'slide')
  if (only === undefined) return undefined
  const index = Number(only)
  if (!/^\d+$/.test(only.trim()) || !Number.isInteger(index) || index < 0) {
    throw new CliError(
      EXIT.usage,
      `--slide must be one 0-based slide index (e.g. --slide 2), got "${only}"`,
      undefined,
      { reason: 'invalid_argument' },
    )
  }
  return index
}

async function read(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const unit = unitsFlag(args)
  const path = resolveInput(file, ctx)
  const opened = await openDeck(readInput(path))
  const index = slideFlag(args, opened.deck.slides.length)
  const deck = describeDeck(
    opened,
    index,
    flagBool(args, 'full'),
    previewChars(args, PREVIEW_CHARS),
    flagBool(args, 'layouts'),
    unit,
  )
  return {
    summary: `${basename(path)}: ${deck.slides} slides${deck.layouts ? `, ${deck.layouts.length} layouts` : ''}`,
    detail: {
      ...deck,
      units: `${unitsNote(unit)}; slide ids s_<n> and element ids e_* are durable op targets; layouts[].name/index feed addSlideWithLayout`,
      ...(flagBool(args, 'comments') ? { comments: listDeckComments(opened) } : {}),
    },
  }
}

function unitsFlag(args: Parameters<CommandDef['run']>[0]): ReadUnit {
  const value = flagString(args, 'units')
  if (value === undefined) return 'emu'
  if (!isReadUnit(value)) {
    throw new CliError(
      EXIT.usage,
      `--units must be one of ${READ_UNITS.join(', ')}, got "${value}"`,
      { valid_values: READ_UNITS },
      { reason: 'invalid_argument' },
    )
  }
  return value
}

function unitsNote(unit: ReadUnit): string {
  if (unit === 'emu') return 'EMU (914400 per inch)'
  const dpi = unit === 'px' ? ' at 96 dpi' : ''
  return `${unit}${dpi} (${emuPer(unit)} EMU each; box and size carry unit: "${unit}"); ops take the same lengths as strings such as "1.5${unit}"`
}

async function apply(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const mode = batchMode(args)
  const { text, source } = readOpsInput(args, ctx)
  const ops = inlineLocalFiles(parseOps(text, source), ctx)
  const opened = await openDeck(readInput(path))
  const dryRun = flagBool(args, 'dry-run')
  // One transaction per op, as `create` does: the executor validates a batch
  // against the pre-transaction deck, so a slide added by op 0 would not exist
  // for op 1 in a single transaction. Atomic still means nothing is written
  // unless every op applied; the other modes keep what applied and report the rest.
  const records: NonNullable<TxnResult['records']> = []
  const failures: NonNullable<TxnResult['failures']> = []
  // dry-run plan lines keep the caller's op index, so they line up with failures
  const plan: string[] = []
  let applied = 0
  for (const [index, op] of ops.entries()) {
    // the op's own isolation mode, so a per_op failure is not worded as an atomic rollback
    const r = applyOps(opened, [op], { isolation: mode === 'atomic' ? 'atomic' : 'per_op' })
    if (r.applied) {
      applied++
      records.push(...(r.records ?? []))
      const slide = r.records?.[0]?.slideId
      plan.push(`${index}: ${op.op}${slide ? ` on ${slide}` : ''}`)
      continue
    }
    if (mode === 'atomic') throw failedBatch(txnFailure(r, index), ops.length)
    failures.push(...(r.failures ?? []).map((f) => ({ ...f, index })))
    if (mode === 'stop_on_error') break
  }
  const r: TxnResult = { applied: records.length > 0, records, failures }
  const counts = batchCounts(ops.length, applied, failures.length)
  const finish = (base: CommandResult): CommandResult => {
    const { failures: classified, ...detail } = txnDetail(r)
    return batchResult({ ...base, detail }, counts, (classified as OpFailure[] | undefined) ?? [])
  }
  if (!applied) throw failedBatch(txnFailure(r), ops.length)
  if (dryRun) {
    // the batch ran on the in-memory deck only: nothing is applied to the file
    r.applied = false
    r.dryRun = true
    r.plan = plan
    return finish({ summary: `dry run: ${applied} of ${ops.length} ops validated` })
  }
  const output = resolveOutput(flagString(args, 'out'), ctx, {
    fallback: path,
    force: flagBool(args, 'force'),
    // in-place edits overwrite by design; --out onto another existing file needs --force
    fresh: flagString(args, 'out') !== undefined,
  })
  writeOutput(output, await saveDeck(opened))
  return finish({
    summary: `applied ${applied} of ${ops.length} ops to ${basename(output)}`,
    outputPath: output,
  })
}

/** Geometry audit per slide: out of bounds, text overflow, overlapping content, with durable ids. */
async function audit(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const bytes = readInput(path)
  const opened = await openDeck(bytes)
  const index = slideFlag(args, opened.deck.slides.length)
  const pages = await auditDeckBytes(bytes, index)
  const { counts, issues, slides } = deckAuditDetail(pages)
  const failing = pages.filter((p) => p.issues.length > 0)
  return {
    summary: failing.length
      ? `${basename(path)}: ${counts.error + counts.warning} issue(s) on ${failing.length} of ${pages.length} slide(s)`
      : `${basename(path)}: ${pages.length} slide(s), no layout issues`,
    detail: {
      issues,
      counts,
      slides,
      metrics: METRICS_NOTE,
      ids: 'element ids match `slides read` / `slides apply` targets; `suggest` is a setTransform op (EMU) for `slides apply`',
    },
  }
}

/**
 * Findings for one deck-flow artifact: an outline (core hook + page plan) or a
 * single page spec, told apart by their shape. Errors exit 1 so a script can
 * gate on them; warnings are advice.
 */
const PROMPT_STAGES = ['style', 'outline', 'page', 'repair'] as const

/**
 * The system and user text of one generation request, built by the functions
 * the app's AI panel calls, so a request assembled outside the app (a training
 * sample, an evaluation run) is the one a model gets in production.
 */
async function prompt(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const stage = flagString(args, 'stage')
  if (!stage || !(PROMPT_STAGES as readonly string[]).includes(stage)) {
    throw new CliError(
      EXIT.usage,
      `--stage must be one of ${PROMPT_STAGES.join(', ')}`,
      undefined,
      {
        reason: stage ? 'invalid_argument' : 'missing_argument',
      },
    )
  }
  const path = resolveInput(file, ctx)
  let request: unknown
  try {
    request = JSON.parse(readFileSync(path, 'utf-8'))
  } catch (err) {
    throw new CliError(
      EXIT.usage,
      `${basename(path)}: invalid JSON (${(err as Error).message})`,
      undefined,
      { reason: 'invalid_json' },
    )
  }
  if (!request || typeof request !== 'object' || Array.isArray(request)) {
    throw new CliError(EXIT.usage, `${basename(path)}: expected one request object`, undefined, {
      reason: 'invalid_argument',
    })
  }
  const missing = PROMPT_REQUIRED[stage as (typeof PROMPT_STAGES)[number]].filter(
    (key) => (request as Record<string, unknown>)[key] === undefined,
  )
  if (missing.length) {
    throw new CliError(
      EXIT.usage,
      `${basename(path)}: a ${stage} request needs ${missing.join(', ')}`,
      undefined,
      { reason: 'invalid_argument' },
    )
  }
  const text =
    stage === 'style'
      ? styleRequest(request as StyleRequest)
      : stage === 'outline'
        ? outlineRequest(request as OutlineRequest)
        : stage === 'repair'
          ? pageRepairRequest({ images: [], ...(request as Omit<PageRepairRequest, 'images'>) })
          : pageRequest({ images: [], ...(request as Omit<PageRequest, 'images'>) })
  return {
    summary: `${stage} request: system ${text.system.length} chars, user ${text.user.length} chars`,
    detail: { stage, promptVersion: PROMPT_VERSION, system: text.system, user: text.user },
  }
}

const METRICS_NOTE =
  'text is measured in its font when this machine has the family, by heuristic glyph widths otherwise'

const PAGE_REQUIRED = [
  'canvasW',
  'canvasH',
  'style',
  'coreHook',
  'pageIndex',
  'totalPages',
  'title',
  'layout',
  'brief',
] as const

const PROMPT_REQUIRED: Record<(typeof PROMPT_STAGES)[number], readonly string[]> = {
  style: ['topic'],
  outline: ['topic', 'count'],
  page: PAGE_REQUIRED,
  repair: [...PAGE_REQUIRED, 'spec', 'issues'],
}

async function check(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const text = readFileSync(path, 'utf-8')
  const dir = dirname(path)
  if (looksLikeOutline(text)) {
    const r = parseOutline(text)
    if (!r.ok) {
      throw new CliError(EXIT.usage, `${basename(path)}: ${r.error}`, undefined, {
        reason: 'invalid_argument',
      })
    }
    const errors = r.issues.filter((i) => i.level === 'error')
    const style = findStageFiles(dir, ctx).style
    const detail = {
      kind: 'outline',
      pages: r.outline.pages.length,
      issues: r.issues,
      notes: style
        ? []
        : ['no style.json beside the outline: write the deck style before the pages'],
      next: 'write pages/01.json … one file per outline page, running `genoffice slides check <page.json>` on each',
    }
    if (errors.length) {
      throw new CliError(
        EXIT.usage,
        `${basename(path)}: ${errors.length} error(s) in the outline`,
        detail,
      )
    }
    return {
      summary: `${basename(path)}: ${r.outline.pages.length} pages, ${r.issues.length ? `${r.issues.length} warning(s)` : 'no findings'}`,
      detail,
    }
  }
  const explicit = flagString(args, 'outline')
  const stage = stageContext(dir, ctx, explicit ? resolveInput(explicit, ctx) : undefined)
  const page = pageFlagValue(args) ?? pageIndexOf(path)
  const r = await checkPageSpec(text, path, ctx, { context: stage, page })
  const outline = r.stage?.outline ?? []
  const offPalette = r.stage?.offPalette ?? []
  const count = r.fix.length + r.imageFailures.length + outline.length + offPalette.length
  const detail = {
    kind: 'page',
    page,
    fix: r.fix,
    advice: r.advice,
    imageFailures: r.imageFailures,
    measured: r.measured,
    ...fontsDetail(r.fonts),
    outline: stage.outline ? { file: stage.outline.file, findings: outline } : null,
    style: stage.style
      ? {
          file: stage.style.file,
          offPalette,
          ...(offPalette.length
            ? {
                note: `colors the deck style does not name; add them to ${basename(stage.style.file)} or use its colors`,
              }
            : {}),
        }
      : null,
    notes: stage.notes,
    metrics: METRICS_NOTE,
  }
  const errors = outline.filter((o) => o.level === 'error')
  if (errors.length) {
    throw new CliError(
      EXIT.usage,
      `${basename(path)}: ${errors.length} error(s) against ${basename(stage.outline!.file)} pages[${page}]`,
      detail,
    )
  }
  const advice = r.advice.length ? `, ${r.advice.length} note(s) in advice` : ''
  return {
    summary: count
      ? `${basename(path)}: ${count} finding(s) to fix${advice}`
      : `${basename(path)}: page builds clean${advice}`,
    detail,
  }
}

/** The photos the outline plans: every query searched once, the results saved, one suggested per page, a contact sheet per query. */
async function images(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const assets = assertAllowed(
    resolve(ctx.cwd, flagString(args, 'out') ?? join(dirname(path), 'assets')),
    ctx.env,
    'write',
  )
  return oneAtATime(assets, () => imagesInto(assets, path, args, ctx))
}

async function imagesInto(
  assets: string,
  path: string,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const outline = readOutline(path)
  const only = pageFlagValue(args)
  if (only !== undefined && only >= outline.pages.length) {
    throw new CliError(
      EXIT.usage,
      `--page ${only}: the outline has ${outline.pages.length} pages`,
      { valid_range: [0, outline.pages.length - 1] },
      { reason: 'out_of_range' },
    )
  }
  const max = Math.min(MAX_CANDIDATES, resultCount(flagString(args, 'max')) ?? DEFAULT_CANDIDATES)
  await prepareCloud(ctx.env)
  const settings = aiSettingsPath(ctx.env)
  // pictures are generated where GenOffice has image generation configured, and not planned for otherwise
  const canGenerate = imageGenerationAvailable(readAiSettingsFile(settings), hasGskAuth())
  // the style of this deck is the one beside its outline, not one a folder above
  const styleFile = join(dirname(path), 'style.json')
  const look = existsSync(styleFile)
    ? pictureLook(readFileSync(assertAllowed(styleFile, ctx.env, 'read'), 'utf-8'))
    : ''
  // as the app: a canvas nearer 4:3 than 16:9 takes 4:3 pictures
  const [w, h] = outline.size ?? [16, 9]
  const aspect = w * 3 < h * 4.5 ? '4:3' : '16:9'
  const reply = flagString(args, 'pick')
  const pickedQuery = flagString(args, 'query')
  if (reply !== undefined && only === undefined) {
    throw new CliError(EXIT.usage, '--pick answers for one page: add --page <n>', undefined, {
      reason: 'missing_argument',
    })
  }
  const found = await resolveDeckImages(outline, assets, ctx, {
    max,
    ...(only === undefined ? {} : { only }),
    ...(ctx.keepsRunning ? { keepsRunning: true } : {}),
    ...(reply === undefined
      ? {}
      : {
          pick: {
            page: only!,
            reply,
            ...(pickedQuery === undefined ? {} : { query: pickedQuery }),
          },
        }),
    ...(canGenerate
      ? {
          generate: async (prompt: string) => {
            const r = await generateImageTool(
              settings,
              { prompt: look ? `${prompt}\n\n${look}` : prompt, aspectRatio: aspect },
              { mediaRoots: localMediaRoots() },
            )
            if (!r.url) throw new Error(r.error ?? 'image generation failed')
            return loadGeneratedImage(r.url)
          },
        }
      : {}),
    search: async (query, count) => {
      const r = await imageSearchTool(settings, query, count)
      if (r.method === 'error') throw new Error(r.error ?? 'image search failed')
      return r.images
    },
  }).catch((err: unknown) => {
    if (err instanceof PickError)
      throw new CliError(EXIT.usage, err.message, undefined, { reason: 'invalid_argument' })
    throw err
  })
  const queries = found.pages.flatMap((p) => p.queries)
  const failed = queries.filter((q) => q.error && !q.generated)
  if (failed.length && queries.every((q) => q.candidates.length === 0)) {
    throw new CliError(EXIT.app, failed[0]!.error!, undefined, {
      suggestion:
        'run `genoffice capabilities --json`: without image search, plan pages that need no photo',
    })
  }
  const notes = failed.map(
    (q) => `the search for "${q.query}" failed (${q.error}): run the command again for it`,
  )
  for (const q of queries) {
    if (q.generated && q.error)
      notes.push(
        `the picture "${q.query}" was not generated (${q.error}): run the command again for it, or compose the page without it`,
      )
  }
  if (!canGenerate && found.planned > found.made) {
    notes.push(
      `image generation is not configured: ${found.planned - found.made} picture(s) the outline plans in image_prompts were not made; compose those pages without them`,
    )
  }
  await writeContactSheets(found.pages, assets, ctx, ctx.log).catch((err: unknown) => {
    notes.push(
      `no contact sheets (${err instanceof Error ? err.message : String(err)}): open the candidate files to look at them`,
    )
  })
  const searched = queries.filter((q) => !q.generated)
  const empty = searched.filter((q) => q.candidates.length === 0).length
  const generated = found.planned
    ? `, ${found.made} of ${found.planned} generated picture(s) made`
    : ''
  return {
    summary: `${searched.length} photo(s) planned on ${found.pages.length} page(s), ${searched.length - empty} with candidates, ${found.searched} search(es) made${generated}, in ${assets}`,
    outputPath: assets,
    detail: {
      pages: found.pages,
      previews: queries.flatMap((q) => (q.sheet ? [{ path: q.sheet }] : [])),
      notes,
      next: 'look at each contact sheet and answer for its page with `--page <n> --pick "<numbers that fit, closest first>"` (add `--query` when the page has several searches), or `--pick "none: <plainer words>"` when every candidate shows something else: that search is made once and its sheet comes back. Be generous: a candidate fits when it shows the subject, and only one that is plainly a different place, thing or topic is left out. `suggested` is then the page\'s picture, one no other page was given, and it goes on the page; a generated picture is its page\'s own and goes on it as it is',
    },
  }
}

function pageFlagValue(args: Parameters<CommandDef['run']>[0]): number | undefined {
  const raw = flagString(args, 'page')
  if (raw === undefined) return undefined
  if (!/^\d+$/.test(raw.trim())) {
    throw new CliError(
      EXIT.usage,
      `--page must be one 0-based outline index (e.g. --page 2), got "${raw}"`,
      undefined,
      { reason: 'invalid_argument' },
    )
  }
  return Number(raw)
}

function looksLikeOutline(text: string): boolean {
  try {
    const v = JSON.parse(text) as Record<string, unknown> | null
    if (!v || typeof v !== 'object' || Array.isArray(v) || !Array.isArray(v.pages)) return false
    // a multi-page deck spec also has "pages", but its entries carry elements, not briefs
    return !v.pages.some((p) => p && typeof p === 'object' && 'elements' in (p as object))
  } catch {
    return false
  }
}

/** One page rebuilt from its spec in place of slide --slide; the other slides keep their ids and content. */
async function replace(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  if (slideFlagValue(args) === undefined)
    throw new CliError(EXIT.usage, 'missing --slide <n>', undefined, { reason: 'missing_argument' })
  const path = resolveInput(file, ctx)
  const specFile = flagString(args, 'spec')
  if (!specFile)
    throw new CliError(EXIT.usage, 'missing --spec <page.json>', undefined, {
      reason: 'missing_argument',
    })
  const specPath = resolveInput(specFile, ctx)
  const opened = await openDeck(readInput(path))
  const index = slideFlag(args, opened.deck.slides.length)!
  const explicit = flagString(args, 'outline')
  const stage = stageContext(
    dirname(specPath),
    ctx,
    explicit ? resolveInput(explicit, ctx) : undefined,
  )
  const r = await replaceSlideFromSpec(
    opened,
    index,
    readFileSync(specPath, 'utf-8'),
    specPath,
    ctx,
    stage,
  )
  const output = resolveOutput(flagString(args, 'out'), ctx, {
    fallback: path,
    force: flagBool(args, 'force'),
    fresh: flagString(args, 'out') !== undefined,
  })
  writeOutput(output, await saveDeck(opened))
  return {
    summary: `replaced slide ${index} of ${basename(output)} from ${basename(specPath)}`,
    outputPath: output,
    detail: {
      slide: index,
      issues: r.warnings,
      imageFailures: r.imageFailures,
      ...fontsDetail(r.fonts),
      outline: stage.outline
        ? { file: stage.outline.file, findings: r.stage?.outline ?? [] }
        : null,
      offPalette: r.stage?.offPalette ?? [],
      notes: stage.notes,
      next: 'element ids on the rebuilt slide are new: run `genoffice slides read` before targeting them',
    },
  }
}

/** One PNG per slide, through the app's PDF export (hidden GenOffice process) and pdfium. */
async function render(
  file: string | undefined,
  args: Parameters<CommandDef['run']>[0],
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const outDir = outputDirectory(flagString(args, 'out'), ctx)
  const scale = parseScale(flagString(args, 'scale'))
  const opened = await openDeck(readInput(path))
  const only = slideFlag(args, opened.deck.slides.length)
  const files = await renderToPngs(path, ctx, { outDir, scale, only, log: ctx.log })
  return {
    summary: `rendered ${files.length} slide(s) to ${outDir}`,
    outputPath: outDir,
    detail: { files: files.map(({ page, ...f }) => ({ slide: page, ...f })) },
  }
}
