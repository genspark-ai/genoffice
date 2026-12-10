import type { RenderSlide } from '@genoffice/pptx-render'

export interface PageDraft {
  slide: RenderSlide
  /** Index of the slide the page replaces; absent for a page that lands after the last one */
  at?: number
}

interface DraftBuild {
  slide: RenderSlide
  elements: number
}

/**
 * Draws a page while its spec arrives: one build at a time, always of the
 * latest text, and only when it holds more elements than the one shown.
 */
export function createPageDraftFeed(deps: {
  build: (partial: string, have: number) => Promise<DraftBuild | null>
  show: (slide: RenderSlide) => void
  intervalMs: number
}) {
  let latest = ''
  let have = 0
  let building = false
  let closed = false
  let timer: ReturnType<typeof setTimeout> | null = null
  const schedule = () => {
    if (timer === null && !closed) timer = setTimeout(() => void run(), deps.intervalMs)
  }
  const run = async () => {
    timer = null
    if (closed || building) return
    building = true
    const text = latest
    try {
      const built = await deps.build(text, have)
      // an answer that started over since is not this page any more
      if (built && !closed && latest.startsWith(text) && built.elements > have) {
        have = built.elements
        deps.show(built.slide)
      }
    } catch {
      // a draft that cannot be drawn is skipped; the page itself is built from the whole answer
    } finally {
      building = false
      if (latest !== text) schedule()
    }
  }
  return {
    push(text: string): void {
      latest = text
      schedule()
    },
    /** The next answer is a new spec from its first element */
    restart(): void {
      latest = ''
      have = 0
    },
    close(): void {
      closed = true
      if (timer !== null) clearTimeout(timer)
    },
  }
}

/** The drafts of the pages being written; the one shown is the earliest page's. */
export function createPageDraftBoard(publish: (draft: PageDraft | null) => void) {
  const drafts = new Map<number, PageDraft & { written: boolean }>()
  const shown = () => {
    const first = Math.min(...drafts.keys())
    const draft = drafts.get(first)
    publish(
      draft ? { slide: draft.slide, ...(draft.at !== undefined ? { at: draft.at } : {}) } : null,
    )
  }
  return {
    show(page: number, draft: PageDraft): void {
      drafts.set(page, { ...draft, written: false })
      shown()
    },
    /** The page is written: its draft stays until the page itself is in the deck */
    written(page: number): void {
      const draft = drafts.get(page)
      if (draft) draft.written = true
    },
    drop(page: number): void {
      if (drafts.delete(page)) shown()
    },
    dropWritten(): void {
      let dropped = false
      for (const [page, draft] of drafts) if (draft.written && drafts.delete(page)) dropped = true
      if (dropped) shown()
    },
    clear(): void {
      if (!drafts.size) return
      drafts.clear()
      shown()
    },
  }
}
