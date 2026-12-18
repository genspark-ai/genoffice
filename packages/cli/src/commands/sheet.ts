import { readFileSync } from 'node:fs'
import { basename } from 'node:path'
import { flagBool, flagString } from '../args'
import {
  cellEditsFromInputs,
  READ_WHERE,
  readSheet,
  workbookSummary,
  writeWorkbook,
  type CellInput,
  type ReadWhere,
  readExternalLinks,
  updateExternalLinkCaches,
  breakExternalLinks,
  recalcWorkbook,
} from '../formats/xlsx'
import { checkWorkbook, SHEET_CHECKS } from '../formats/xlsx-check'
import { runWorkbookDsl, SUPPORTED_DSL_OPS, type DslOutcome } from '../formats/xlsx-dsl'
import { hasGatewayPayloads, type GatewayPayloads } from '../formats/xlsx-gateway-ops'
import { readInput, resolveInput, resolveOutput } from '../fs'
import type { CommandContext, CommandDef } from '../registry'
import { checkResult } from '../check'
import { CliError, EXIT, type CommandResult, type Warning } from '../result'
import { didYouMean, sheetNotFoundHints } from '../suggest'
import {
  BATCH_OPTIONS,
  batchCounts,
  batchMode,
  batchResult,
  failedBatch,
  pinnedFailure,
  type BatchMode,
} from '../batch'
import type { OpFailure } from '../op-errors'

const FORMULAS_NOT_CACHED = (message: string): Warning => ({ code: 'formulas_not_cached', message })
const FORMULA_ERRORS = (message: string): Warning => ({ code: 'formula_errors', message })
const DEPENDENTS_NOT_RECALCULATED = (message: string): Warning => ({
  code: 'dependents_not_recalculated',
  message,
})

export const sheetCommand: CommandDef = {
  name: 'sheet',
  summary: 'Read or edit an .xlsx with the same write path the app uses.',
  usage:
    'sheet <read|apply|links|check|recalc> <file.xlsx> (--cells <file|-> | --ops <file|->) [options]',
  options: [
    { name: 'sheet', value: 'name', description: 'worksheet (default: the active one)' },
    { name: 'range', value: 'A1:D20', description: 'read: cell range (default: up to 500×100)' },
    { name: 'cols', value: 'A,C,E:G', description: 'read: only these columns of the range' },
    {
      name: 'max-rows',
      value: 'n',
      description: 'read: stop after n rows; the result says how many rows the range has',
    },
    {
      name: 'where',
      value: 'kind',
      description: `read: only cells of one kind (${READ_WHERE.join(' | ')}) as { ref, value, formula }, no row grid`,
    },
    {
      name: 'stats',
      description:
        'read: counts (non-empty, formulas, errors, numbers, text), used range and sheet list instead of the cells',
    },
    {
      name: 'formats',
      description:
        'read: also return cell formats (bold, fill, number format, alignment) by address, column widths and row heights',
    },
    {
      name: 'notes',
      description:
        "read: list the sheet's notes and threaded comments (sheet, A1 address, author, text; threads and replies add id, parentId, date, done)",
    },
    {
      name: 'cells',
      value: 'file',
      description:
        'apply: JSON array of { "cell": "B2", "sheet"?, "value"? | "formula"?, "style"? }; "-" reads stdin',
    },
    {
      name: 'ops',
      value: 'file',
      description:
        'apply: JSON array of workbook DSL ops (the in-app propose_operations vocabulary; `genoffice guide sheets`); "-" reads stdin',
    },
    { name: 'dry-run', description: 'apply: validate and print the plan without writing' },
    ...BATCH_OPTIONS,
    {
      name: 'out',
      value: 'path',
      description: 'apply/links/recalc: write here instead of in place',
    },
    {
      name: 'force',
      description:
        'apply/links/recalc: overwrite an existing --out file, or write while GenOffice has the file open',
    },
    {
      name: 'update',
      description:
        "links: re-read reachable sources and write the computed values as the formulas' cached values (formulas untouched)",
    },
    {
      name: 'break',
      value: 'indices',
      description:
        "links: break these 1-based link indices (comma-separated) — formulas become their cached values, the links' parts are removed and surviving links renumber",
    },
  ],
  async run(args, ctx) {
    const [verb, file] = args.positionals
    switch (verb) {
      case 'read':
        return read(file, args, ctx)
      case 'apply':
        return apply(file, args, ctx)
      case 'check':
        return check(file, ctx)
      case 'links':
        return links(file, args, ctx)
      case 'recalc':
        return recalc(file, args, ctx)
      default:
        throw new CliError(
          EXIT.usage,
          'expected "sheet read <file>", "sheet apply <file>", "sheet links <file>", "sheet check <file>", or "sheet recalc <file>"',
          undefined,
          {
            reason: verb === undefined ? 'missing_argument' : 'invalid_argument',
            suggestion: 'run `genoffice help sheet`',
          },
        )
    }
  },
}

type Args = Parameters<CommandDef['run']>[0]

/** Findings never fail the command: the exit code is 0 and the agent decides what to fix. */
async function check(file: string | undefined, ctx: CommandContext): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const { issues } = await checkWorkbook(readInput(path))
  return checkResult(
    path,
    issues,
    SHEET_CHECKS,
    'cached values are read from the file, nothing is recalculated; number_overflow widths are approximate (Calibri metrics)',
  )
}

/**
 * Recalculates every formula with the local engine and writes the results as
 * the formulas' cached values: what a workbook a library wrote without cached
 * values needs before it is read, checked or sent. Errors the formulas compute
 * are findings, not a failure: the exit code is 0 and the agent decides.
 */
async function recalc(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const output = resolveOutput(flagString(args, 'out'), ctx, {
    fallback: path,
    force: flagBool(args, 'force'),
    // in-place recalculation overwrites by design; --out onto another existing file needs --force
    fresh: flagString(args, 'out') !== undefined,
  })
  const report = await recalcWorkbook(path, output)
  const errorCount = Object.values(report.errors).reduce((sum, cells) => sum + cells.length, 0)
  const warnings: Warning[] = []
  if (report.uncomputed.length)
    warnings.push({
      code: 'formulas_not_computed',
      message: `${report.uncomputed.length} formula(s) the local engine could not compute (${list(report.uncomputed)}); they keep the file's cached value, or none, and recalculate when the file opens in Excel`,
    })
  if (report.disagreed.length)
    warnings.push({
      code: 'engine_disagrees',
      message: `${report.disagreed.length} formula(s) the local engine computes as an error where the file caches a value (${list(report.disagreed)}); the file's value is kept`,
    })
  if (report.spills.length)
    warnings.push({
      code: 'spills_not_refreshed',
      message: `${report.spills.length} array spill cell(s) changed but cannot be rewritten (${list(report.spills)}); they refresh when the file opens in Excel`,
    })
  return {
    summary:
      `recalculated ${report.recalculated} of ${report.formulas} formula(s)` +
      (errorCount
        ? `; ${errorCount} compute an error (${Object.keys(report.errors).join(', ')})`
        : '; no errors'),
    outputPath: output,
    detail: { ...report },
    ...(warnings.length ? { warnings } : {}),
  }
}

const list = (cells: readonly string[]) =>
  cells.slice(0, 3).join(', ') + (cells.length > 3 ? ', …' : '')

async function read(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const where = readWhere(flagString(args, 'where'))
  const stats = flagBool(args, 'stats')
  const { rows, formulas, ...data } = await readSheet(path, {
    sheet: flagString(args, 'sheet'),
    range: flagString(args, 'range'),
    formats: flagBool(args, 'formats'),
    notes: flagBool(args, 'notes'),
    cols: flagString(args, 'cols'),
    maxRows: positiveInt(flagString(args, 'max-rows'), '--max-rows'),
    where,
    stats,
  })
  const filled = rows.filter((r) => r.some((v) => v !== null)).length
  const head = `${basename(path)} · ${data.sheet}!${data.range}`
  const summary = data.stats
    ? `${head}: ${data.stats.nonEmpty} non-empty cells, ${data.stats.formulas} formulas, ${data.stats.errors} errors`
    : where
      ? `${head}: ${data.matches} ${where} cells`
      : `${head}: ${filled} non-empty rows`
  const detail: Record<string, unknown> = {
    ...(where || data.stats ? {} : { rows, formulas }),
    ...data,
    units:
      'rows are 0-based row order within the range; formulas and formats keyed by A1 address; features describe the sheet (merges and hyperlinks: the range)',
  }
  const notes: string[] = []
  if (where && data.matches! > data.cells!.length)
    notes.push(
      `${data.cells!.length} of ${data.matches} matching cells listed; narrow --range or --cols`,
    )
  if (data.rowsShown < data.rowsTotal) {
    const [, col, row] = /^([A-Z]+)(\d+):/.exec(data.range)!
    const [, endCol] = /:([A-Z]+)\d+$/.exec(data.range)!
    const next = `${col}${Number(row) + data.rowsShown}:${endCol}${Number(row) + data.rowsTotal - 1}`
    notes.push(`${data.rowsShown} of ${data.rowsTotal} rows shown; continue with --range ${next}`)
  }
  if (notes.length) detail.note = notes.join('; ')
  return { summary, detail }
}

function readWhere(value: string | undefined): ReadWhere | undefined {
  if (value === undefined) return undefined
  if ((READ_WHERE as readonly string[]).includes(value)) return value as ReadWhere
  const guess = didYouMean(value, READ_WHERE)
  throw new CliError(
    EXIT.usage,
    `--where must be one of ${READ_WHERE.join(', ')} (got ${value})`,
    { supported: READ_WHERE },
    {
      reason: 'invalid_argument',
      ...(guess ? { suggestion: `did you mean --where ${guess}` } : {}),
    },
  )
}

function positiveInt(value: string | undefined, flag: string): number | undefined {
  if (value === undefined) return undefined
  const n = Number(value)
  if (!Number.isInteger(n) || n < 1)
    throw new CliError(EXIT.usage, `${flag} must be a positive integer (got ${value})`, undefined, {
      reason: 'invalid_argument',
    })
  return n
}

async function links(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const breakFlag = flagString(args, 'break')
  const update = flagBool(args, 'update')
  if (breakFlag !== undefined && update) {
    throw new CliError(
      EXIT.usage,
      '--break and --update cannot combine: an update re-reads the sources, a break severs them',
      undefined,
      { reason: 'invalid_argument' },
    )
  }
  // --break and --update write, so they honour --out/--force, the allowed
  // write roots and the "open in GenOffice" guard like apply does
  const writeOutput = () =>
    resolveOutput(flagString(args, 'out'), ctx, {
      fallback: path,
      force: flagBool(args, 'force'),
      // in-place edits overwrite by design; --out onto another existing file needs --force
      fresh: flagString(args, 'out') !== undefined,
    })
  if (breakFlag !== undefined) {
    const indices = [
      ...new Set(
        breakFlag.split(',').map((part) => {
          const n = Number(part.trim())
          if (!Number.isInteger(n) || n < 1)
            throw new CliError(
              EXIT.usage,
              `--break takes 1-based link indices (got ${part.trim()})`,
              undefined,
              { reason: 'invalid_argument' },
            )
          return n
        }),
      ),
    ].sort((a, b) => a - b)
    const output = writeOutput()
    const result = await breakExternalLinks(path, output, indices)
    return {
      summary: `broke ${result.removedLinks} link(s): formulas are now literals, surviving links renumbered`,
      outputPath: output,
      detail: { broken: indices, ...result },
    }
  }
  if (update) {
    const output = writeOutput()
    const result = await updateExternalLinkCaches(path, output)
    return {
      summary:
        `updated ${result.updated} formula cache(s) from ${result.reachable} reachable link(s)` +
        (result.broken > 0 ? `; ${result.broken} broken link(s) kept their cached values` : ''),
      outputPath: output,
      detail: result,
    }
  }
  const links = await readExternalLinks(path)
  const reachable = links.filter((link) => link.reachable).length
  return {
    summary:
      links.length === 0
        ? `${basename(path)} has no external links`
        : `${basename(path)}: ${links.length} external link(s), ${reachable} reachable`,
    detail: {
      links,
      units:
        'index is the [n] formulas use; source is the resolved path; reachable = the file exists',
    },
  }
}

async function apply(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const cellsSpec = flagString(args, 'cells')
  const opsSpec = flagString(args, 'ops')
  if (!cellsSpec && !opsSpec)
    throw new CliError(EXIT.usage, 'missing --cells <file|-> or --ops <file|->', undefined, {
      reason: 'missing_argument',
    })
  if (opsSpec) return applyOps(path, opsSpec, args, ctx)
  return applyCells(path, cellsSpec!, args, ctx)
}

function readJsonList(spec: string, flag: string, ctx: CommandContext): unknown[] {
  const text =
    spec === '-' ? readFileSync(0, 'utf-8') : readFileSync(resolveInput(spec, ctx), 'utf-8')
  let parsed: unknown
  try {
    parsed = JSON.parse(text)
  } catch (err) {
    throw new CliError(
      EXIT.usage,
      `${flag}: not valid JSON (${(err as Error).message})`,
      undefined,
      { reason: 'invalid_json' },
    )
  }
  const list = Array.isArray(parsed)
    ? parsed
    : parsed && typeof parsed === 'object' && Array.isArray((parsed as { ops?: unknown }).ops)
      ? (parsed as { ops: unknown[] }).ops
      : null
  if (!list?.length)
    throw new CliError(EXIT.usage, `${flag}: expected a non-empty JSON array`, undefined, {
      reason: 'invalid_argument',
    })
  return list
}

async function applyOps(
  path: string,
  spec: string,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const ops = readJsonList(spec, '--ops', ctx)
  const source = readFileSync(path)
  const mode = batchMode(args)
  const { outcome: r, failures, applied } = await runBatch(source, ops, mode, args, ctx, path)
  const counts = batchCounts(ops.length, applied, failures.length)
  const detail: Record<string, unknown> = {
    plan: r.plan,
    cells: r.edits.length,
    structural: r.structuralOps.reduce((n, s) => n + s.ops.length, 0),
    ...(hasGatewayPayloads(r.gateway) ? { features: featureCounts(r.gateway) } : {}),
    sheets_changed: r.sheetPlan
      ? r.sheetPlan.additions.length + r.sheetPlan.removals.length + r.sheetPlan.renames.length
      : 0,
  }
  for (const message of r.warnings) ctx.warn({ code: 'op_warning', message })
  if (flagBool(args, 'dry-run')) {
    return batchResult(
      { summary: `dry run: ${applied} of ${ops.length} ops validated, nothing written`, detail },
      counts,
      failures,
    )
  }
  const output = resolveOutput(flagString(args, 'out'), ctx, {
    fallback: path,
    force: flagBool(args, 'force'),
    // in-place edits overwrite by design; --out onto another existing file needs --force
    fresh: flagString(args, 'out') !== undefined,
  })
  const w = await writeWorkbook(source, r.edits, output, {
    plan: r.sheetPlan,
    structuralOps: r.structuralOps,
    renames: r.renames,
    gateway: r.gateway,
  })
  return batchResult(
    {
      summary: `applied ${applied} of ${ops.length} ops to ${basename(output)}`,
      outputPath: output,
      detail: {
        ...detail,
        formulas: w.formulas,
        cached_values: w.cachedValues,
      },
      ...writeWarnings(w),
    },
    counts,
    failures,
  )
}

/**
 * The DSL plans the whole list against one in-memory workbook and rejects on
 * the first bad op. A non-atomic run drops that op (best effort) or everything
 * from it on (stop on error) and plans the rest again from the file, so an op
 * that only worked because of a rejected one fails too instead of half-applying.
 * Rejections the DSL cannot pin to one op (a forbidden mix of ops) stay fatal.
 */
async function runBatch(
  source: Buffer,
  ops: unknown[],
  mode: BatchMode,
  args: Args,
  ctx: CommandContext,
  sourcePath: string,
): Promise<{ outcome: DslOutcome; failures: OpFailure[]; applied: number }> {
  const failures: OpFailure[] = []
  // the DSL's own error per dropped op: its detail (sheets, supported, …) and hints are the contract
  const dropped: CliError[] = []
  let pending = ops.map((op, index) => ({ op, index }))
  for (;;) {
    try {
      const outcome = await runWorkbookDsl(
        source,
        pending.map((p) => p.op),
        flagString(args, 'sheet'),
        ctx,
        { sourcePath },
      )
      return { outcome, failures, applied: pending.length }
    } catch (err) {
      const f = pinnedFailure(err)
      if (mode === 'atomic' || !f || !pending[f.index] || !(err instanceof CliError)) {
        throw mode === 'atomic' && err instanceof CliError ? failedBatch(err, ops.length) : err
      }
      const index = pending[f.index]!.index
      failures.push({ ...f, index })
      dropped.push(
        new CliError(
          err.code,
          err.message.replace(/^ops\[\d+\]/, `ops[${index}]`),
          { ...err.detail, failures: [{ ...f, index }] },
          { reason: err.reason, suggestion: err.suggestion },
        ),
      )
      pending =
        mode === 'stop_on_error'
          ? pending.slice(0, f.index)
          : pending.filter((_, i) => i !== f.index)
      if (!pending.length) {
        // gateway rejections surface after planning, so the first one found is not always the lowest index
        const first = [...dropped].sort(
          (a, b) =>
            (a.detail!.failures as OpFailure[])[0]!.index -
            (b.detail!.failures as OpFailure[])[0]!.index,
        )[0]!
        throw new CliError(
          first.code,
          `no ops were applied: ${first.message}`,
          { ...first.detail, failures, batch: batchCounts(ops.length, 0, failures.length) },
          { reason: first.reason, suggestion: first.suggestion },
        )
      }
    }
  }
}

/** What the batch writes beyond cells, for the plan report. */
function featureCounts(g: GatewayPayloads): Record<string, number> {
  const counts: Record<string, number> = {
    charts: g.visualAdditions.filter((v) => v.chart).length + g.chartEdits.length,
    images: g.visualAdditions.filter((v) => v.image).length + g.cellImageAdditions.length,
    shapes: g.visualAdditions.filter((v) => v.shape).length,
    tables: g.tableAdditions.length,
    hyperlinks: g.hyperlinkEdits.reduce((n, s) => n + s.edits.length, 0),
    notes: g.noteStates.length,
    filters: g.filterStates.length,
    conditional_formats: g.cfStates.reduce((n, s) => n + s.rules.length, 0),
    data_validations: g.dvStates.reduce((n, s) => n + s.rules.length, 0),
    page_setup: g.pageSetupStates.length,
    hidden_ranges: g.hiddenOps.reduce((n, s) => n + s.ops.length, 0),
    sheet_tabs: g.tabs.moves.length + g.tabs.hidden.length + g.tabs.duplicates.length,
    protections: g.sheetProtections.length,
    defined_names: g.definedNamesState?.names.length ?? 0,
    pivots: g.pivotAdditions.length,
    sparklines: g.sparklineAdditions.reduce((n, s) => n + s.cells.length, 0),
  }
  return Object.fromEntries(Object.entries(counts).filter(([, n]) => n > 0))
}

async function applyCells(
  path: string,
  spec: string,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const inputs = readJsonList(spec, '--cells', ctx)
  // addresses are checked before the workbook engine is even started
  cellEditsFromInputs(inputs as CellInput[], '')
  const output = flagBool(args, 'dry-run')
    ? undefined
    : resolveOutput(flagString(args, 'out'), ctx, {
        fallback: path,
        force: flagBool(args, 'force'),
        // in-place edits overwrite by design; --out onto another existing file needs --force
        fresh: flagString(args, 'out') !== undefined,
      })
  const summary = await workbookSummary(path)
  const defaultSheet = flagString(args, 'sheet') ?? summary.activeSheet ?? summary.sheets[0]?.name
  if (!defaultSheet) throw new CliError(EXIT.conversion, 'workbook has no sheets')
  const known = new Set(summary.sheets.map((s) => s.name))
  const edits = cellEditsFromInputs(inputs as CellInput[], defaultSheet)
  const unknown = edits.find((e) => !known.has(e.sheetName))
  if (unknown) {
    throw new CliError(
      EXIT.usage,
      `sheet not found: ${unknown.sheetName}`,
      { sheets: [...known] },
      sheetNotFoundHints(unknown.sheetName, [...known]),
    )
  }
  if (output === undefined) {
    return {
      summary: `dry run: ${edits.length} cell edit(s) validated, nothing written`,
      detail: { cells: edits.length },
    }
  }
  const r = await writeWorkbook(readFileSync(path), edits, output)
  return {
    summary: `wrote ${r.cells} cells to ${basename(output)}`,
    outputPath: output,
    detail: {
      cells: r.cells,
      formulas: r.formulas,
      cached_values: r.cachedValues,
    },
    ...writeWarnings(r),
  }
}

function writeWarnings(w: {
  warning?: string
  formulaError?: string
  dependentsWarning?: string
  notes?: Warning[]
}): {
  warnings?: Warning[]
} {
  const warnings = [
    ...(w.warning ? [FORMULAS_NOT_CACHED(w.warning)] : []),
    ...(w.formulaError ? [FORMULA_ERRORS(w.formulaError)] : []),
    ...(w.dependentsWarning ? [DEPENDENTS_NOT_RECALCULATED(w.dependentsWarning)] : []),
    ...(w.notes ?? []),
  ]
  return warnings.length ? { warnings } : {}
}

export { SUPPORTED_DSL_OPS }
