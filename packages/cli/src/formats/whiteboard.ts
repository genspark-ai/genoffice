import { randomUUID } from 'node:crypto'
import { z } from 'zod'
import {
  MAX_BOARD_BYTES,
  blankBoard,
  boardSchema,
  encodeBoard,
  type Board,
} from '../../../../apps/whiteboard/src/shared/board'
import {
  ADD_SHAPES,
  OP_CATALOG,
  OP_COLORS,
  applyOps,
  clipObjectText,
  describeBoard,
  opSchema,
  type OpsResult,
  type RejectReason,
} from '../../../../apps/whiteboard/src/ops'
import type { BatchMode } from '../batch'
import { withFingerprint, type JsonSchema, type OpCatalog, type OpEntry } from '../op-catalog'
import type { OpFailure } from '../op-errors'
import { CliError, EXIT, type ErrorReason } from '../result'
import { didYouMean } from '../suggest'

export { blankBoard, type Board }

/** Same parse and size cap the app applies when it opens a .whiteboard file. */
export function openBoard(bytes: Uint8Array, path: string): Board {
  if (bytes.length > MAX_BOARD_BYTES) {
    throw new CliError(
      EXIT.file,
      `${path}: ${bytes.length} bytes exceeds the ${MAX_BOARD_BYTES} byte whiteboard limit`,
      { bytes: bytes.length, cap: MAX_BOARD_BYTES },
      { reason: 'resource_limit' },
    )
  }
  let parsed: unknown
  try {
    parsed = JSON.parse(Buffer.from(bytes).toString('utf8'))
  } catch (err) {
    throw new CliError(EXIT.file, `${path}: not a whiteboard file (${(err as Error).message})`)
  }
  const board = boardSchema.safeParse(parsed)
  if (!board.success) {
    const issue = board.error.issues[0]
    throw new CliError(
      EXIT.file,
      `${path}: not a whiteboard file (${issue?.path.join('.') || 'board'}: ${issue?.message})`,
    )
  }
  return board.data
}

export function saveBoard(board: Board): string {
  try {
    return encodeBoard(board)
  } catch (err) {
    throw new CliError(EXIT.file, (err as Error).message, undefined, { reason: 'resource_limit' })
  }
}

export function parseBoardOps(text: string, source: string): unknown[] {
  let parsed: unknown
  try {
    parsed = JSON.parse(text)
  } catch (err) {
    throw new CliError(
      EXIT.usage,
      `${source}: not valid JSON (${(err as Error).message})`,
      undefined,
      { reason: 'invalid_json' },
    )
  }
  const ops = Array.isArray(parsed)
    ? parsed
    : parsed && typeof parsed === 'object' && Array.isArray((parsed as { ops?: unknown }).ops)
      ? (parsed as { ops: unknown[] }).ops
      : null
  if (!ops) {
    throw new CliError(
      EXIT.usage,
      `${source}: expected an array of ops or { "ops": [...] }`,
      undefined,
      { reason: 'invalid_argument' },
    )
  }
  return ops
}

const OP_NAMES: readonly string[] = OP_CATALOG.map((entry) => entry.name)

const WHY: Record<RejectReason, { reason: ErrorReason; text: string }> = {
  invalid: { reason: 'op_rejected', text: 'the fields do not match the op' },
  missing: { reason: 'target_not_found', text: 'no object has that id' },
  locked: { reason: 'op_rejected', text: 'the object is locked; unlock it first' },
  unsupported: { reason: 'op_rejected', text: 'this kind of object does not take the op' },
  limit: { reason: 'resource_limit', text: 'over the op or object limit' },
}

function failure(index: number, op: string | undefined, why: RejectReason): OpFailure {
  if (why === 'invalid' && !OP_NAMES.includes(op ?? '')) {
    const guess = op ? didYouMean(op, OP_NAMES) : undefined
    return {
      index,
      op: op ?? '',
      error: op ? `unknown op "${op}"` : 'the entry has no "op"',
      reason: 'unknown_op',
      supported: [...OP_NAMES],
      ...(guess ? { did_you_mean: guess } : {}),
    }
  }
  const entry = OP_CATALOG.find((e) => e.name === op)
  return {
    index,
    op: op ?? '',
    error: `${op}: ${WHY[why].text}`,
    reason: WHY[why].reason,
    ...(why === 'invalid' && entry ? { usage: `Usage: {"op":"${op}", ${entry.fields}}` } : {}),
  }
}

export interface BoardBatch {
  board: Board
  /** ops that changed the board, by their place in the list */
  applied: OpsResult['applied']
  failures: OpFailure[]
  /** ops that changed some of their objects and were refused on others: in both lists above */
  partial: number[]
}

function partialOps(applied: OpsResult['applied'], failures: OpFailure[]): number[] {
  const failed = new Set(failures.map((f) => f.index))
  return applied.map((a) => a.index).filter((index) => failed.has(index))
}

/**
 * Runs the list the way the app's panel does (one pass, a bad op skipped), then
 * cuts it to what the batch mode keeps: stop_on_error reruns the ops before the
 * first rejection so nothing after it lands.
 */
export function runBoardOps(board: Board, raw: readonly unknown[], mode: BatchMode): BoardBatch {
  const run = (list: readonly unknown[]) => applyOps(board, list, { id: randomUUID })
  let result = run(raw)
  const failures = result.rejected.map((r) => failure(r.index, r.op, r.reason))
  if (mode === 'stop_on_error' && failures.length) {
    result = run(raw.slice(0, failures[0]!.index))
    return {
      board: result.board,
      applied: result.applied,
      failures: failures.slice(0, 1),
      partial: [],
    }
  }
  return {
    board: result.board,
    applied: result.applied,
    failures,
    partial: partialOps(result.applied, failures),
  }
}

export const PREVIEW_CHARS = 300

export function boardDetail(board: Board, previewMax = PREVIEW_CHARS): Record<string, unknown> {
  const objects = clipObjectText(
    describeBoard(board, { maxObjects: board.shapes.length, maxText: Infinity, maxEach: Infinity }),
    previewMax,
  )
  const kinds: Record<string, number> = {}
  for (const o of objects) kinds[o.type] = (kinds[o.type] ?? 0) + 1
  return { title: board.title, count: board.shapes.length, kinds, objects }
}

const GROUPS: { name: string; summary: string; ops: string[] }[] = [
  { name: 'objects', summary: 'add, change, move, resize, rotate, delete', ops: [] },
  { name: 'connectors', summary: 'attach and detach connectors', ops: ['connect', 'disconnect'] },
  { name: 'style', summary: 'text, outline, line and arrowhead look', ops: ['style'] },
  {
    name: 'arrange',
    summary: 'lock, stacking order, align, distribute, group, re-layout',
    ops: ['lock', 'unlock', 'order', 'align', 'distribute', 'group', 'ungroup', 'layout'],
  },
]

/** The catalog `guide whiteboard` prints: names, fields and notes from the app's op list, schemas from its validator. */
export function whiteboardCatalog(): OpCatalog {
  const json = z.toJSONSchema(opSchema, { io: 'input', unrepresentable: 'any' }) as JsonSchema
  const variants = (json.oneOf ?? json.anyOf ?? []) as JsonSchema[]
  const schemaOf = (name: string) => variants.find((v) => v.properties?.op?.const === name)
  const grouped = new Set(GROUPS.flatMap((g) => g.ops))
  const groups = GROUPS.map((g) => ({
    ...g,
    ops: g.ops.length ? g.ops : OP_NAMES.filter((name) => !grouped.has(name)),
  }))
  const ops: OpEntry[] = OP_CATALOG.map((entry) => ({
    op: entry.name,
    group: groups.find((g) => g.ops.includes(entry.name))!.name,
    signature: `{${entry.fields}}`,
    note: entry.does,
    schema: schemaOf(entry.name),
  }))
  return withFingerprint({ domain: 'whiteboard', groups, ops })
}

export const WHITEBOARD_GUIDE_NOTES = [
  'Whiteboard ops (genoffice whiteboard apply --ops): a JSON array; every entry has "op".',
  '"id" is one object id or an array of ids from `genoffice whiteboard read`; "add" may name its object with "id" so later ops in the same list can use it.',
  'Coordinates are board pixels, x right and y down, top-left corner of the object.',
  `"shape": ${ADD_SHAPES.join(', ')}.`,
  `Colors are #rrggbb; the palette is ${Object.entries(OP_COLORS)
    .map(([name, hex]) => `${name} ${hex}`)
    .join(', ')}.`,
  'Not available as ops: pictures, pen strokes, lanes and pools, free arrows.',
]
