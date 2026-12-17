import type { PDFPageProxy } from 'pdfjs-dist'
import { readRenderOperatorList } from './night-image-overlay'

/**
 * One page is drawn at a time. PDF.js draws on the main thread and reads pages
 * in a single worker, so drawing several at once is no faster; it only makes
 * everything each page needs to be drawn exist at the same moment, which for
 * pages of dense vector art is gigabytes.
 */
export class TurnAbandoned extends Error {}

export interface RenderTurn {
  /** resolves when it is this caller's turn; rejects with TurnAbandoned if given up first */
  ready: Promise<void>
  /** give the turn up or hand it on; safe to call more than once */
  done(): void
  /** stop waiting; a turn already held stays held until `done`, so a draw that was cancelled keeps it until it has stopped */
  leave(): void
}

interface Waiting {
  priority: number
  grant: () => void
}

const waiting: Waiting[] = []
let busy = false

function next(): void {
  if (busy) return
  let best = -1
  for (let i = 0; i < waiting.length; i++) {
    if (best < 0 || waiting[i]!.priority < waiting[best]!.priority) best = i
  }
  if (best < 0) return
  busy = true
  waiting.splice(best, 1)[0]!.grant()
}

/** Lower `priority` goes first; equal priorities go in the order they asked */
export function renderTurn(priority: number): RenderTurn {
  let state: 'waiting' | 'held' | 'over' = 'waiting'
  let entry: Waiting | null = null
  let abandon: (error: Error) => void = () => undefined
  const ready = new Promise<void>((resolve, reject) => {
    abandon = reject
    entry = {
      priority,
      grant: () => {
        state = 'held'
        resolve()
      },
    }
    waiting.push(entry)
  })
  ready.catch(() => undefined)
  next()
  const leave = (): void => {
    if (state !== 'waiting') return
    state = 'over'
    const at = entry ? waiting.indexOf(entry) : -1
    if (at >= 0) waiting.splice(at, 1)
    abandon(new TurnAbandoned())
  }
  return {
    ready,
    leave,
    done: () => {
      if (state !== 'held') return leave()
      state = 'over'
      busy = false
      next()
    },
  }
}

/** the page on screen */
export const PAGE_TURN = 0
/** its thumbnail, and passes that only read a page */
export const BACKGROUND_TURN = 1

/** operators in one page past which drawing it leaves gigabytes behind: a figure of a million vector paths */
const HEAVY_PAGE_OPERATORS = 200_000

/**
 * A page that was just drawn lets go of what PDF.js keeps to draw it again; it
 * is read anew for the next draw. After a heavy page the view's memory is
 * collected at once, before the next page is drawn: left to itself the engine
 * collects those path objects late, and the next page's pile up on top.
 */
export async function releaseDrawnPage(
  page: { cleanup(): unknown },
  operators: number,
): Promise<void> {
  page.cleanup()
  if (operators < HEAVY_PAGE_OPERATORS) return
  await window.pdfApi.collectGarbage().catch(() => undefined)
}

type DrawRequest = Parameters<PDFPageProxy['render']>[0]

export interface DrawOutcome {
  /** how many operators the page had, as far as the draw got */
  operators: number
  failure: { error: unknown } | null
}

/** Draws; the draw's own data is out of reach once this returns, whether or not it failed */
export async function drawAndCount(page: PDFPageProxy, request: DrawRequest): Promise<DrawOutcome> {
  const task = page.render(request)
  const failure = await task.promise.then(
    () => null,
    (error: unknown) => ({ error }),
  )
  return { operators: readRenderOperatorList(task)?.fnArray.length ?? 0, failure }
}

/** A draw outside the page view (an export, a picture for recognition): in its turn, released when done */
export async function drawPageOnce(page: PDFPageProxy, request: DrawRequest): Promise<void> {
  const turn = renderTurn(BACKGROUND_TURN)
  await turn.ready
  let drawn: DrawOutcome = { operators: 0, failure: null }
  try {
    drawn = await drawAndCount(page, request)
  } finally {
    await releaseDrawnPage(page, drawn.operators).finally(turn.done)
  }
  if (drawn.failure) throw drawn.failure.error
}
