import { randomUUID } from 'node:crypto'
import { z } from 'zod'
import {
  MAX_BOARD_BYTES,
  blankBoard as newBoard,
  encodeBoard,
  pageView,
  type Board,
} from '../../../../apps/whiteboard/src/shared/board'
import { MARKER_GROUPS } from '../../../../apps/whiteboard/src/shared/mind-markers'
import { pictureSize } from '../../../../apps/whiteboard/src/shared/picture-size'
import { decoded } from '../../../../apps/whiteboard/src/renderer/import/text'
import { tableOf } from '../../../../apps/whiteboard/src/renderer/table-data/rows'
import { readBoard } from '../../../../apps/whiteboard/src/shared/read-board'
import {
  ADD_SHAPES,
  MAX_OPS,
  OP_CATALOG,
  OP_COLORS,
  PAGE_OP_CATALOG,
  applyBoardOps,
  clipObjectText,
  describeBoard,
  opSchema,
  pageOpSchema,
  type BoardOpsResult,
  type RejectReason,
} from '../../../../apps/whiteboard/src/ops'
import type { BatchMode } from '../batch'
import { withFingerprint, type JsonSchema, type OpCatalog, type OpEntry } from '../op-catalog'
import type { OpFailure } from '../op-errors'
import { CliError, EXIT, type ErrorReason } from '../result'
import { didYouMean } from '../suggest'

export { type Board }

export const blankBoard = (title: string): Board => newBoard(title, randomUUID)

/** The whole file in numbers: its pages, and its objects by kind over all of them. */
export function boardSummary(board: Board): {
  title: string
  pages: number
  objects: number
  kinds: Record<string, number>
} {
  const kinds: Record<string, number> = {}
  let objects = 0
  for (const page of board.pages)
    for (const { type } of describeBoard(page, { maxObjects: page.shapes.length, maxText: 0 })) {
      kinds[type] = (kinds[type] ?? 0) + 1
      objects++
    }
  return { title: board.title, pages: board.pages.length, objects, kinds }
}

/** Same parse and size cap the app applies when it opens a .board file. */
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
    throw new CliError(
      EXIT.file,
      `${path}: not a whiteboard file (${(err as Error).message})`,
      undefined,
      {
        suggestion:
          'a drawing of another app (.xmind, .mm, .opml, .drawio, .excalidraw, .mmd, .vsdx) becomes a board with `genoffice convert <file> --to board`',
      },
    )
  }
  try {
    return readBoard(parsed)
  } catch (err) {
    const issue = err instanceof z.ZodError ? err.issues[0] : undefined
    throw new CliError(
      EXIT.file,
      `${path}: not a whiteboard file (${issue?.path.join('.') || 'board'}: ${issue?.message ?? (err as Error).message})`,
    )
  }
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

/**
 * The ops with what they name by `file` read in: a picture as the data URL the board keeps,
 * a table as its rows. An op that gives the content itself is left as it is.
 */
export function withOpFiles(ops: unknown[], read: (path: string) => Uint8Array): unknown[] {
  return ops.map((entry) => {
    const op = entry as { op?: unknown; file?: unknown; src?: unknown; rows?: unknown } | null
    if (!op || typeof op !== 'object' || typeof op.file !== 'string') return entry
    const { file, ...rest } = op
    if (op.op === 'picture' && op.src === undefined) {
      const bytes = read(file)
      const kind = pictureSize(bytes)?.kind
      if (!kind)
        throw new CliError(
          EXIT.file,
          `${file}: not a picture a board holds (png, jpeg, gif or webp)`,
        )
      return { ...rest, src: `data:image/${kind};base64,${Buffer.from(bytes).toString('base64')}` }
    }
    if (op.op === 'table' && op.rows === undefined) {
      const table = tableOf(decoded(read(file)))
      if (!table)
        throw new CliError(
          EXIT.file,
          `${file}: not a table (at least two rows of two columns, separated by tabs, commas or semicolons)`,
        )
      return { ...rest, rows: table.rows }
    }
    return entry
  })
}

const ALL_OPS = [...OP_CATALOG, ...PAGE_OP_CATALOG]
const OP_NAMES: readonly string[] = ALL_OPS.map((entry) => entry.name)

const WHY: Record<RejectReason, { reason: ErrorReason; text: string }> = {
  invalid: { reason: 'op_rejected', text: 'the fields do not match the op' },
  missing: { reason: 'target_not_found', text: 'no object has that id' },
  locked: { reason: 'op_rejected', text: 'the object is locked; unlock it first' },
  unsupported: { reason: 'op_rejected', text: 'this kind of object does not take the op' },
  limit: { reason: 'resource_limit', text: 'over the op or object limit' },
}

const PAGE_WHY: Record<string, Partial<Record<RejectReason, string>>> = {
  add_page: { limit: 'the board has as many pages as it can hold' },
  rename_page: { unsupported: 'the page already has that name' },
  delete_page: { unsupported: 'a board keeps one page; this is the only one' },
  use_page: { missing: 'the board has no page with that number' },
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
  const entry = ALL_OPS.find((e) => e.name === op)
  return {
    index,
    op: op ?? '',
    // past the most a list holds, the list is what is over the limit
    error: `${op}: ${(index < MAX_OPS && PAGE_WHY[op ?? '']?.[why]) || WHY[why].text}`,
    reason: WHY[why].reason,
    ...(why === 'invalid' && entry
      ? { usage: `Usage: {"op":"${op}"${entry.fields ? `, ${entry.fields}` : ''}}` }
      : {}),
  }
}

export interface BoardBatch {
  board: Board
  /** the page the list ended on, counted from 1 */
  page: number
  /** ops that changed the board, by their place in the list */
  applied: BoardOpsResult['applied']
  failures: OpFailure[]
  /** ops that changed some of their objects and were refused on others: in both lists above */
  partial: number[]
}

function partialOps(applied: BoardOpsResult['applied'], failures: OpFailure[]): number[] {
  const failed = new Set(failures.map((f) => f.index))
  return applied.map((a) => a.index).filter((index) => failed.has(index))
}

/**
 * Runs the list the way the app's panel does (one pass, a bad op skipped), then
 * cuts it to what the batch mode keeps: stop_on_error reruns the ops before the
 * first rejection so nothing after it lands.
 */
export function runBoardOps(
  board: Board,
  raw: readonly unknown[],
  mode: BatchMode,
  page = 1,
): BoardBatch {
  const start = pageAt(board, page).id
  const run = (list: readonly unknown[]) => {
    const result = applyBoardOps(board, start, list, { id: randomUUID })
    return { ...result, page: result.board.pages.findIndex((p) => p.id === result.page) + 1 }
  }
  let result = run(raw)
  const failures = result.rejected.map((r) => failure(r.index, r.op, r.reason))
  if (mode === 'stop_on_error' && failures.length) {
    result = run(raw.slice(0, failures[0]!.index))
    return {
      board: result.board,
      page: result.page,
      applied: result.applied,
      failures: failures.slice(0, 1),
      partial: [],
    }
  }
  return {
    board: result.board,
    page: result.page,
    applied: result.applied,
    failures,
    partial: partialOps(result.applied, failures),
  }
}

export const PREVIEW_CHARS = 300

/** The page counted from 1; a board has no page 0 and none past its last. */
export function pageAt(board: Board, page: number): Board['pages'][number] {
  const found = Number.isInteger(page) ? board.pages[page - 1] : undefined
  if (!found) {
    throw new CliError(
      EXIT.usage,
      `--page ${page}: the board has ${board.pages.length} page${board.pages.length === 1 ? '' : 's'}`,
      { pages: board.pages.length },
      { reason: 'target_not_found' },
    )
  }
  return found
}

export function boardDetail(
  board: Board,
  previewMax = PREVIEW_CHARS,
  number = 1,
): Record<string, unknown> {
  const page = pageView(board, pageAt(board, number).id)
  const objects = clipObjectText(
    describeBoard(page, {
      maxObjects: page.shapes.length,
      maxText: Infinity,
      maxEach: Infinity,
      pages: board.pages.map((item) => item.id),
    }),
    previewMax,
  )
  const kinds: Record<string, number> = {}
  for (const o of objects) kinds[o.type] = (kinds[o.type] ?? 0) + 1
  return {
    title: board.title,
    ...(page.pages > 1
      ? {
          page: page.page,
          pages: page.pages,
          ...(page.name ? { pageName: page.name } : {}),
          pageList: page.list?.map((item, index) => ({ page: index + 1, ...item })),
        }
      : {}),
    count: page.shapes.length,
    kinds,
    objects,
  }
}

const PAGE_OP_NAMES_LIST: string[] = PAGE_OP_CATALOG.map((entry) => entry.name)

const GROUPS: { name: string; summary: string; ops: string[] }[] = [
  { name: 'objects', summary: 'add, change, move, resize, rotate, delete', ops: [] },
  { name: 'connectors', summary: 'attach and detach connectors', ops: ['connect', 'disconnect'] },
  {
    name: 'diagrams',
    summary:
      'a whole flow, tree, swimlane, architecture or sequence diagram, laid out for you; a diagram from a table; empty swimlanes',
    ops: ['diagram', 'sequence', 'table', 'pool', 'lane'],
  },
  {
    name: 'mindmap',
    summary:
      'topics, structure, colour theme, markers, labels, collapse, boundary, summary, relationship',
    ops: [
      'topic',
      'reparent',
      'mindmap',
      'structure',
      'theme',
      'mark',
      'label',
      'fold',
      'boundary',
      'summary',
      'relate',
    ],
  },
  { name: 'style', summary: 'text, outline, line and arrowhead look', ops: ['style'] },
  { name: 'pages', summary: 'add, name, delete and change page', ops: PAGE_OP_NAMES_LIST },
  {
    name: 'arrange',
    summary: 'lock, stacking order, align, distribute, group, re-layout',
    ops: ['lock', 'unlock', 'order', 'align', 'distribute', 'group', 'ungroup', 'layout'],
  },
]

/** The catalog `guide whiteboard` prints: names, fields and notes from the app's op list, schemas from its validator. */
export function whiteboardCatalog(): OpCatalog {
  const json = z.toJSONSchema(opSchema, { io: 'input', unrepresentable: 'any' }) as JsonSchema
  const pageJson = z.toJSONSchema(pageOpSchema, { io: 'input' }) as JsonSchema
  const variants = [json, pageJson].flatMap((j) => (j.oneOf ?? j.anyOf ?? []) as JsonSchema[])
  const schemaOf = (name: string) => variants.find((v) => v.properties?.op?.const === name)
  const grouped = new Set(GROUPS.flatMap((g) => g.ops))
  const groups = GROUPS.map((g) => ({
    ...g,
    ops: g.ops.length ? g.ops : OP_NAMES.filter((name) => !grouped.has(name)),
  }))
  const ops: OpEntry[] = ALL_OPS.map((entry) => ({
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
  'To draw a diagram, use one "diagram" op (nodes and edges; the board lays it out) rather than add and connect with positions of your own: layout "layered" for a flow, "tree" for a hierarchy, "mindmap" for a mind map, "lanes" for a swimlane diagram, "tiers" for the layers of an architecture; "sequence" draws a sequence diagram. Its node ids name the objects for the ops after it.',
  'A mind map is a tree whose connectors are branches: `read` marks them "branch", gives the central topic "mindMap" (its structure) and "theme" (where its colours are those of one), and every other topic its "parent". Grow one with "topic", never with add and connect, which make plain objects; "mindmap" turns a tree drawn that way into one. A collapsed topic reads "folded" and its subtopics are off the page until {"op":"fold","open":true}.',
  `Markers of a topic ("mark"), one of a group: ${MARKER_GROUPS.map(([group, names]) => `${group}-${names.map((name) => name.slice(group.length + 1)).join('|')}`).join(', ')}.`,
  'From the command line and the MCP tools, "picture" takes "file" (the path of a png, jpeg, gif or webp) in place of "src", and "table" takes "file" (a .csv or .tsv) in place of "rows".',
  'A topic of a mind map can carry a picture over its words: {"op":"picture","on":<topic id>,"file":...}; it reads back as "picture" with the size it is shown at, and comes and goes with an XMind file.',
  'Swimlanes with a flow in them are one "diagram" with "lanes"; "pool" draws empty lanes to place objects in, and an object reads the "lane" it stands in.',
  'Not available as ops: pen strokes and arrows attached to nothing.',
  'A board has one or more pages, each its own canvas; an object id is found on its own page only. read and apply work on the first page unless --page n names another; `read` lists the pages.',
  'To look at a board, `genoffice render <file.board> --out <dir>` writes one PNG per page (page n is <stem>-0n.png), each cropped to its objects: check a layout and the way the connectors run after an apply.',
  'Page ops in the same list: add_page (the ops after it work on the new page), rename_page, delete_page, use_page {page} (the ops after it work on that page).',
]
