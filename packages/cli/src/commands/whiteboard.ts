import { basename } from 'node:path'
import { flagBool, flagString } from '../args'
import { BATCH_OPTIONS, batchCounts, batchMode, batchResult } from '../batch'
import {
  PREVIEW_CHARS,
  boardDetail,
  openBoard,
  parseBoardOps,
  runBoardOps,
  saveBoard,
  withOpFiles,
} from '../formats/whiteboard'
import { readInput, resolveInput, resolveOutput, writeOutput } from '../fs'
import { readOpsInput } from '../ops-input'
import { previewChars } from '../preview'
import type { CommandContext, CommandDef } from '../registry'
import { CliError, EXIT, type CommandResult } from '../result'

type Args = Parameters<CommandDef['run']>[0]

export const whiteboardCommand: CommandDef = {
  name: 'whiteboard',
  summary:
    'Read a whiteboard file (.board, or an older .whiteboard): its objects with ids, position, size, color, text and connectors; or edit it with the ops the in-app AI uses. A board with several pages is read and edited a page at a time (--page), and its ops can add, name and delete pages.',
  usage: 'whiteboard <read|apply> <file.board> [options]',
  options: [
    {
      name: 'page',
      value: 'n',
      description: 'the page to read, or the page apply starts on, counted from 1 (default 1)',
    },
    { name: 'full', description: 'read: whole text of every object instead of previews' },
    {
      name: 'max-chars',
      value: 'n',
      description: `read: preview length per object (default ${PREVIEW_CHARS}); a clipped text ends in …(+n chars) and its object carries textTruncated and textLength`,
    },
    { name: 'ops', value: 'file', description: 'apply: JSON ops file, or "-" for stdin' },
    { name: 'dry-run', description: 'apply: validate and print the plan without writing' },
    ...BATCH_OPTIONS,
    {
      name: 'isolation',
      value: 'mode',
      description: 'apply: atomic (default) or per_op (same as --best-effort)',
    },
    { name: 'out', value: 'path', description: 'apply: write here instead of in place' },
    {
      name: 'force',
      description:
        'apply: overwrite an existing --out file, or write while GenOffice has the file open',
    },
  ],
  async run(args, ctx) {
    const [verb, file] = args.positionals
    if (verb === 'read') return read(file, args, ctx)
    if (verb === 'apply') return apply(file, args, ctx)
    throw new CliError(EXIT.usage, 'expected "whiteboard read|apply <file.board>"', undefined, {
      reason: verb === undefined ? 'missing_argument' : 'invalid_argument',
      suggestion: 'run `genoffice help whiteboard`',
    })
  },
}

function pageNumber(args: Args): number {
  const raw = flagString(args, 'page')
  if (raw === undefined) return 1
  const page = Number(raw)
  if (!Number.isInteger(page) || page < 1) {
    throw new CliError(EXIT.usage, `--page ${raw}: expected a page number from 1`, undefined, {
      reason: 'invalid_argument',
    })
  }
  return page
}

async function read(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const max = previewChars(args, PREVIEW_CHARS)
  const detail = boardDetail(openBoard(readInput(path), path), max, pageNumber(args))
  return {
    summary: detail.pages
      ? `${basename(path)}: page ${detail.page} of ${detail.pages}, ${detail.count} objects`
      : `${basename(path)}: ${detail.count} objects`,
    detail: {
      ...detail,
      units:
        'board pixels, x right and y down; x, y is the top-left corner. ids are durable op targets; a connector lists the ids it joins as from/to',
    },
  }
}

async function apply(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const mode = batchMode(args)
  const { text, source } = readOpsInput(args, ctx)
  const ops = withOpFiles(parseBoardOps(text, source), (given) =>
    readInput(resolveInput(given, ctx)),
  )
  const board = openBoard(readInput(path), path)
  const batch = runBoardOps(board, ops, mode, pageNumber(args))
  // an op refused on some of its objects counts as failed, also when it changed the others
  const failed = new Set(batch.failures.map((f) => f.index)).size
  const whole = batch.applied.length - batch.partial.length
  const counts = batchCounts(ops.length, whole, failed)
  const partly = batch.partial.length
    ? {
        partly_applied: batch.partial,
        note: `${batch.partial.length} of the failed ops changed the objects they could; they count as failed, not applied`,
      }
    : {}
  const plan = batch.applied.map((a) => `${a.index}: ${a.op} ${a.ids.join(' ')}`)
  const rejected = (): CliError => {
    const first = batch.failures[0]
    return new CliError(
      EXIT.usage,
      first
        ? `op ${first.index} rejected: ${first.error}. Nothing was applied.`
        : 'no ops to apply',
      { failures: batch.failures, batch: batchCounts(ops.length, 0, batch.failures.length) },
      {
        reason: first?.reason ?? 'missing_argument',
        suggestion: first
          ? 'fix the op (`genoffice guide whiteboard` lists the ops, `genoffice whiteboard read <file> --json` the ids), then resend the whole batch; --best-effort keeps the ops that can apply'
          : undefined,
      },
    )
  }
  if (!batch.applied.length || (mode === 'atomic' && batch.failures.length)) throw rejected()
  const finish = (base: CommandResult): CommandResult =>
    batchResult(
      { ...base, detail: { ...base.detail, applied: plan, ...partly } },
      counts,
      batch.failures,
    )
  if (flagBool(args, 'dry-run')) {
    return finish({
      summary: `dry run: ${whole} of ${ops.length} ops validated`,
      detail: { dryRun: true },
    })
  }
  const bytes = saveBoard(batch.board)
  const output = resolveOutput(flagString(args, 'out'), ctx, {
    fallback: path,
    force: flagBool(args, 'force'),
    fresh: flagString(args, 'out') !== undefined,
  })
  writeOutput(output, bytes)
  return finish({
    summary: `applied ${whole} of ${ops.length} ops to ${basename(output)}`,
    outputPath: output,
    detail: {
      ...(batch.board.pages.length > 1
        ? { page: batch.page, pages: batch.board.pages.length }
        : {}),
      objects: batch.board.pages[batch.page - 1]!.shapes.length,
    },
  })
}
