import type { SectionSettings } from '@genoffice/docx-engine'
import type { Node as DocumentNode } from '@tiptap/pm/model'
import type { ModelLayoutEnvironment } from './model-layout-environment'
import {
  INITIAL_LAYOUT_BLOCKS,
  type LayoutAncestor,
  type LayoutAppearance,
  type LayoutInputBlock,
  type LayoutRequest,
  type LayoutResponse,
  type WireLayout,
} from './model-layout-protocol'
import type { ModelFlowSource } from './pagination-model'
import type { BlockPlan } from './pagination-plan'
import type { ModelPageSettings } from './pagination-model-layout'
import type { TableGridEdit } from './editor/table-sizing'
import { appendTailCuts } from './pagination-cuts'
import {
  appendTailFills,
  appendTailPatches,
  markGridPublication,
  shiftBlock,
  shiftSlice,
} from './pagination-model-tail'

type Source = Pick<ModelFlowSource, 'doc' | 'plans' | 'metaOf' | 'marginTopPx' | 'hasVertical'>
type GridPaint = Extract<LayoutResponse, { type: 'grid-paint' }>['pages']
type Page = Extract<LayoutResponse, { type: 'page' }>['body']
type Target = Extract<LayoutResponse, { type: 'locate' }>['target']
type Reply = Extract<LayoutResponse, { type: 'page' | 'locate' }>

function ancestor(el: HTMLElement): LayoutAncestor {
  return {
    tag: el.localName,
    className: el.className,
    style: el.style.cssText,
    dir: el.dir || undefined,
    lang: el.lang || undefined,
    theme: el.dataset.theme,
    id: el.id || undefined,
    data: Object.fromEntries(
      Array.from(el.attributes)
        .filter((a) => a.name.startsWith('data-') && a.name !== 'data-model-viewport')
        .map((a) => [a.name, a.value]),
    ),
  }
}
export function layoutAppearance(
  host: HTMLElement,
  pageAttributes: Record<string, string>,
): LayoutAppearance {
  const doc = host.ownerDocument
  const ancestors: LayoutAncestor[] = []
  for (let el: HTMLElement | null = host; el && el !== doc.body; el = el.parentElement)
    ancestors.push(ancestor(el))
  return {
    html: ancestor(doc.documentElement),
    body: ancestor(doc.body),
    ancestors: ancestors.reverse(),
    css: Array.from(
      doc.querySelectorAll('head style:not([data-vite-dev-id]), body style'),
      (style) => style.textContent ?? '',
    ),
    pageAttributes,
  }
}

/** Only the changed contiguous interval is serialized. Identity is preserved by
 * ProseMirror for all untouched top-level nodes after a transaction. */
export function layoutInputRange(
  previous: DocumentNode | undefined,
  doc: DocumentNode,
  gridEdit?: TableGridEdit,
) {
  if (gridEdit && previous === gridEdit.previous)
    return { from: gridEdit.index, end: gridEdit.index + 1, remove: 1 }
  let from = 0,
    previousEnd = previous?.childCount ?? 0,
    end = doc.childCount
  if (previous) {
    while (from < previousEnd && from < end && previous.child(from) === doc.child(from)) from++
    while (
      previousEnd > from &&
      end > from &&
      previous.child(previousEnd - 1) === doc.child(end - 1)
    ) {
      previousEnd--
      end--
    }
  }
  return { from, end, remove: previousEnd - from }
}

function wirePlan(plan: BlockPlan) {
  const { node: _node, pos: _pos, ...fields } = plan
  return fields
}

function inputBlock(source: Source, index: number): LayoutInputBlock {
  const node = source.doc.child(index)
  const plan = source.plans?.get(node)
  const data: LayoutInputBlock = { node: node.toJSON() }
  if (plan) data.plan = wirePlan(plan)
  if (typeof node.attrs.docxIndex === 'number') data.meta = source.metaOf?.(node.attrs.docxIndex)
  return data
}

function yieldInput() {
  const scheduler = (globalThis as { scheduler?: { yield(): Promise<void> } }).scheduler
  return scheduler?.yield() ?? new Promise<void>((resolve) => setTimeout(resolve, 0))
}

type LayoutPresentation = {
  environment: ModelLayoutEnvironment
  appearance: LayoutAppearance
  fallback: SectionSettings
  mirrorMargins: boolean
}

function openModelLayoutPort(): MessagePort {
  const { port1, port2 } = new MessageChannel()
  window.postMessage(
    {
      type: 'docs:connect-layout',
      width: window.innerWidth,
      height: window.innerHeight,
      expectedScale: window.devicePixelRatio,
    },
    '*',
    [port2],
  )
  return port1
}

/** Start the isolated runtime before preparing the authored editor state. */
export function reserveModelLayoutPort() {
  let port: MessagePort | undefined = openModelLayoutPort()
  return {
    take() {
      const ready = port
      port = undefined
      return ready
    },
    destroy() {
      port?.close()
      port = undefined
    },
  }
}
export type ModelLayoutReservation = ReturnType<typeof reserveModelLayoutPort>

/** One renderer owns the source, another measures bounded windows. No path or
 * open-file capability crosses the layout port. Replacements are committed at
 * solve so cancellation can discard an incomplete streamed edit. */
export function connectModelLayout(
  init: LayoutPresentation,
  port: MessagePort = openModelLayoutPort(),
) {
  let previous: DocumentNode | undefined
  let received: { publication: number; layout: WireLayout } | undefined
  let readyState = false
  let closed: Error | undefined
  let readyResolve: () => void
  let readyReject: (error: Error) => void
  const ready = new Promise<void>((resolve, reject) => {
    readyResolve = resolve
    readyReject = reject
  })
  void ready.catch(() => {})
  let request = 0
  let solve:
    | {
        revision: number
        settings: ModelPageSettings
        grid: boolean
        publish: (layout: WireLayout, partial: boolean, publication: number) => void
        paintGrid?: (pages: GridPaint) => void
        releaseOpening?: () => void
        resolve: () => void
        reject: (error: Error) => void
      }
    | undefined
  const reads = new Map<
    number,
    {
      revision: number
      publication: number
      resolve: (reply: Reply) => void
      reject: (error: Error) => void
    }
  >()
  const send = (message: LayoutRequest) => port.postMessage(message)
  const fail = (error: Error) => {
    if (closed) return
    closed = error
    window.clearTimeout(timer)
    readyReject(error)
    solve?.reject(error)
    solve = undefined
    for (const pending of reads.values()) pending.reject(error)
    reads.clear()
    port.close()
  }
  const timer = window.setTimeout(
    () => fail(new Error('Docs layout renderer did not start')),
    30000,
  )
  port.onmessage = ({ data }: MessageEvent<LayoutResponse>) => {
    if (data.type === 'ready') {
      if (!readyState && !closed) {
        readyState = true
        window.clearTimeout(timer)
        try {
          send({ type: 'init', ...init })
          readyResolve()
        } catch (error) {
          fail(error as Error)
        }
      }
      return
    }
    if (data.type === 'error') {
      const error = data.aborted
        ? new DOMException(data.message, 'AbortError')
        : new Error(data.message)
      if (data.request !== undefined) {
        reads.get(data.request)?.reject(error)
        reads.delete(data.request)
      } else if (data.revision === undefined) fail(error)
      else if (solve?.revision === data.revision) {
        solve.reject(error)
        solve = undefined
      }
      return
    }
    if (data.type === 'grid-paint') {
      if (solve?.revision === data.revision && received?.publication === data.basePublication)
        solve.paintGrid?.(data.pages)
      return
    }
    if (data.type === 'layout') {
      const current = solve
      if (current?.revision !== data.revision) return
      for (const [id, read] of reads) {
        if (read.revision === data.revision && read.publication !== data.publication) {
          read.reject(new DOMException('Page geometry was superseded', 'AbortError'))
          reads.delete(id)
        }
      }
      try {
        let layout = data.layout
        const prefix = data.retainedPrefix
        if (prefix) {
          if (received?.publication !== prefix.publication)
            throw new Error('Missing base publication for retained Docs pages')
          const old = received.layout
          layout = {
            ...layout,
            blocks: old.blocks.slice(0, prefix.block).concat(layout.blocks),
            slices: old.slices.slice(0, prefix.pages).concat(layout.slices),
            cuts: old.cuts.slice(0, prefix.pages).concat(layout.cuts),
            out: appendTailPatches(layout.out, old.out, prefix.top, 0, true),
            rowFills: appendTailFills(layout.rowFills, old.rowFills, prefix.position, true),
          }
        }
        const tail = data.retainedTail
        if (tail) {
          if (received?.publication !== tail.publication)
            throw new Error('Missing base publication for retained Docs pages')
          const old = received.layout
          const { geoms, hfHeights, cuts } = current.settings
          layout = {
            ...layout,
            blocks: layout.blocks.concat(
              old.blocks.slice(tail.block).map((b) => shiftBlock(b, tail.shift)),
            ),
            slices: layout.slices.concat(
              old.slices.slice(tail.oldPage).map((s) => shiftSlice(s, tail.shift)),
            ),
            cuts: appendTailCuts(
              layout.cuts,
              old.cuts.slice(tail.oldPage),
              tail.shift,
              geoms,
              hfHeights,
              cuts,
            ),
            out: appendTailPatches(layout.out, old.out, tail.oldTop, tail.shift),
            rowFills: appendTailFills(layout.rowFills, old.rowFills, tail.position),
          }
        }
        current.publish(layout, data.partial, data.publication)
        if (!data.partial) {
          received = { publication: data.publication, layout }
          if (current.grid && layout.out)
            markGridPublication(layout.slices.length, layout.out, data.layout.cuts.length)
        }
      } catch (error) {
        current.reject(error as Error)
        solve = undefined
        return
      }
      if (!data.partial) {
        current.resolve()
        solve = undefined
      }
      return
    }
    if (data.type === 'source-accepted') {
      if (solve?.revision === data.revision) {
        solve.resolve()
        solve = undefined
      }
      return
    }
    if (data.type === 'opening-complete') {
      if (solve?.revision === data.revision) solve.releaseOpening?.()
      return
    }
    const pending = reads.get(data.request)
    if (pending?.revision === data.revision) {
      reads.delete(data.request)
      pending.resolve(data)
    }
  }
  port.onmessageerror = () => fail(new Error('Unreadable Docs layout message'))
  port.addEventListener('close', () => fail(new Error('Docs layout renderer disconnected')))
  port.start()
  function cancel(revision: number) {
    const error = new DOMException('Layout revision was superseded', 'AbortError')
    if (!closed && readyState) send({ type: 'cancel', revision })
    if (solve?.revision === revision) {
      solve.reject(error)
      solve = undefined
    }
    for (const [id, pending] of reads)
      if (pending.revision === revision) {
        pending.reject(error)
        reads.delete(id)
      }
  }
  function read(message: Extract<LayoutRequest, { type: 'locate' | 'page' }>) {
    if (closed) return Promise.reject(closed)
    return new Promise<Reply>((resolve, reject) => {
      reads.set(message.request, {
        revision: message.revision,
        publication: message.publication,
        resolve,
        reject,
      })
      send(message)
    })
  }
  return {
    configureBeforeReady(next: LayoutPresentation) {
      if (readyState || closed) return false
      init = next
      return true
    },
    async paginate(
      source: Source,
      settings: ModelPageSettings,
      revision: number,
      prefix: boolean,
      signal: AbortSignal,
      publish: (layout: WireLayout, partial: boolean, publication: number) => void,
      gridEdit?: TableGridEdit,
      visiblePages?: readonly number[],
      paintGrid?: (pages: GridPaint) => void,
    ) {
      if (!readyState) await ready
      if (closed) throw closed
      signal.throwIfAborted()
      const { cuts, ...geometry } = settings
      const entries = Array.from({ length: Math.max(1, settings.sections.length) }, (_, i) => i)
      const grid = gridEdit && previous === gridEdit.previous ? gridEdit : undefined
      const { from, end, remove } = layoutInputRange(previous, source.doc, grid)
      const abort = () => cancel(revision)
      signal.addEventListener('abort', abort, { once: true })
      let releaseOpening: (() => void) | undefined
      const opening =
        prefix && from === 0 && end > INITIAL_LAYOUT_BLOCKS
          ? new Promise<void>((resolve) => {
              releaseOpening = resolve
            })
          : undefined
      const done = new Promise<void>((resolve, reject) => {
        solve = {
          revision,
          settings,
          grid: !!grid,
          publish,
          paintGrid,
          releaseOpening,
          resolve,
          reject,
        }
      })
      void done.catch(() => {}) // A worker may reject a batch while the sender yields.
      try {
        send({
          type: 'begin',
          revision,
          from,
          remove,
          ...(grid ? { gridPos: grid.pos, basePublication: received?.publication } : {}),
          visiblePages,
          prefix,
          settings: {
            ...geometry,
            evenOddHf: cuts.evenOddHf,
            titlePg: entries.map((i) => cuts.titlePgOf?.(i)),
            pageNumberFormats: entries.map((i) => cuts.pageNumberFmtOf?.(i)),
          },
          marginTopPx: source.marginTopPx,
          hasVertical: !!source.hasVertical,
        })
        for (let i = from; i < end;) {
          const limit =
            prefix && i < INITIAL_LAYOUT_BLOCKS ? Math.min(end, INITIAL_LAYOUT_BLOCKS) : end
          const batch: Extract<LayoutRequest, { type: 'append' }>['blocks'] = []
          const start = performance.now()
          do {
            const index = i++
            const node = source.doc.child(index)
            batch.push(grid ? { gridAttrs: node.attrs } : inputBlock(source, index))
          } while (i < limit && batch.length < 64 && performance.now() - start < 8)
          send({ type: 'append', revision, blocks: batch })
          if (i < end) {
            // Finish the first-page attempt before the rest of the revision
            // enters the isolated renderer's deserialization queue.
            if (opening && i === INITIAL_LAYOUT_BLOCKS) await Promise.race([opening, done])
            else await yieldInput()
            signal.throwIfAborted()
            if (solve?.revision !== revision) return await done
          }
        }
        // Contextual spacing and list continuation on the first surviving
        // block depend on the predecessor; its PM node is still immutable.
        let following: Extract<LayoutRequest, { type: 'solve' }>['following']
        for (let i = end; !grid && source.plans && i < source.doc.childCount; i++) {
          const node = source.doc.child(i)
          if (node.attrs.invisibleMarker) continue
          const plan = source.plans.get(node)
          if (plan) {
            following = { index: i, plan: wirePlan(plan) }
            break
          }
        }
        send({ type: 'solve', revision, following })
        previous = source.doc
        await done
      } catch (error) {
        cancel(revision)
        throw error
      } finally {
        signal.removeEventListener('abort', abort)
      }
    },
    async page(revision: number, publication: number, index: number): Promise<Page> {
      const result = await read({ type: 'page', revision, publication, request: ++request, index })
      if (result.type !== 'page') throw new Error('Unexpected response to page request')
      return result.body
    },
    async locate(
      revision: number,
      publication: number,
      position: number,
      active?: number,
    ): Promise<Target> {
      const result = await read({
        type: 'locate',
        revision,
        publication,
        request: ++request,
        position,
        active,
      })
      if (result.type !== 'locate') throw new Error('Unexpected response to navigation request')
      return result.target
    },
    cancel,
    destroy() {
      if (!closed && readyState) send({ type: 'close' })
      fail(new DOMException('Document layout closed', 'AbortError'))
      window.postMessage('docs:disconnect-layout', '*')
    },
  }
}
