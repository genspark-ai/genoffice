import { z } from 'zod'
import { MAX_PAGES, pageOf, withPage, type Board, type Page } from '../shared/board'
import { MAX_OPS, applyOps, type RejectedOp } from './board-ops'
import { PAGE_OP_NAMES, type OpName, type PageOpName } from './op-catalog'

const name = z.string().trim().min(1).max(100)

export const pageOpSchema = z.discriminatedUnion('op', [
  z.object({ op: z.literal('add_page'), name: name.optional() }),
  z.object({ op: z.literal('rename_page'), name }),
  z.object({ op: z.literal('delete_page') }),
  z.object({ op: z.literal('use_page'), page: z.number().int().min(1).max(MAX_PAGES) }),
])

export interface BoardOpsResult {
  board: Board
  /** the page the list ended on */
  page: string
  applied: { index: number; op: OpName | PageOpName; ids: string[] }[]
  rejected: RejectedOp[]
}

const isPageOp = (op: unknown): op is PageOpName =>
  typeof op === 'string' && (PAGE_OP_NAMES as readonly string[]).includes(op)

/**
 * A list of operations over a board with pages: object operations change the page the
 * list is on, which starts as `start`, and page operations add, name, remove or change it.
 */
export function applyBoardOps(
  board: Board,
  start: string | undefined,
  raw: readonly unknown[],
  options: { id: () => string; alias?: ReadonlyMap<string, string> },
): BoardOpsResult {
  let next = board
  let on = pageOf(board, start).id
  const applied: BoardOpsResult['applied'] = []
  const rejected: RejectedOp[] = []
  // a name an "add" gave its object holds for the rest of the list
  const names = new Map(options.alias)
  let run: { index: number; entry: unknown }[] = []

  const flush = () => {
    if (!run.length) return
    const at = run.map((item) => item.index)
    const page = pageOf(next, on)
    const result = applyOps(
      page,
      run.map((item) => item.entry),
      {
        id: options.id,
        alias: names,
        learned: names,
        pages: next.pages.map((item) => item.id),
      },
    )
    applied.push(...result.applied.map((item) => ({ ...item, index: at[item.index] })))
    rejected.push(...result.rejected.map((item) => ({ ...item, index: at[item.index] })))
    if (result.board !== page) next = withPage(next, result.board)
    run = []
  }

  raw.forEach((entry, index) => {
    const op = (entry as { op?: unknown } | null)?.op
    if (index >= MAX_OPS) {
      rejected.push({
        index,
        op: typeof op === 'string' ? op.slice(0, 40) : undefined,
        reason: 'limit',
      })
      return
    }
    if (!isPageOp(op)) {
      run.push({ index, entry })
      return
    }
    flush()
    const parsed = pageOpSchema.safeParse(entry)
    if (!parsed.success) {
      rejected.push({ index, op, reason: 'invalid' })
      return
    }
    const { pages } = next
    const here = pages.findIndex((item) => item.id === on)
    const done = () => applied.push({ index, op, ids: [] })
    switch (parsed.data.op) {
      case 'add_page': {
        if (pages.length >= MAX_PAGES) return void rejected.push({ index, op, reason: 'limit' })
        const added: Page = {
          id: options.id(),
          ...(parsed.data.name ? { name: parsed.data.name } : {}),
          shapes: [],
        }
        next = { ...next, pages: [...pages.slice(0, here + 1), added, ...pages.slice(here + 1)] }
        on = added.id
        return void done()
      }
      case 'rename_page': {
        const page = pages[here]
        if (page.name === parsed.data.name)
          return void rejected.push({ index, op, reason: 'unsupported' })
        next = withPage(next, { ...page, name: parsed.data.name })
        return void done()
      }
      case 'delete_page': {
        // a board keeps one page
        if (pages.length < 2) return void rejected.push({ index, op, reason: 'unsupported' })
        next = { ...next, pages: pages.filter((item) => item.id !== on) }
        on = next.pages[Math.min(here, next.pages.length - 1)].id
        return void done()
      }
      case 'use_page': {
        const page = pages[parsed.data.page - 1]
        if (!page) return void rejected.push({ index, op, reason: 'missing' })
        on = page.id
        return void done()
      }
    }
  })
  flush()
  rejected.sort((a, b) => a.index - b.index)
  applied.sort((a, b) => a.index - b.index)
  return { board: next, page: on, applied, rejected }
}
