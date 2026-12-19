import type { Node as DocumentNode } from '@tiptap/pm/model'
import { EditorState } from '@tiptap/pm/state'
import { TableMap } from '@tiptap/pm/tables'
import type { EditorProps } from '@tiptap/pm/view'
import { AuthoredEditor } from './editor/authored-document'
import {
  measureLayoutKeyboardBoundaries,
  type DocumentKeyboardBoundaries,
} from './editor/document-keyboard-boundary'
import { hasLineNumbering } from './editor/line-numbers'
import { editorExtensions } from './editor/extensions'
import { createModelMeasurePreparation } from './editor/model-measure-presentation'
import { createModelMeasureWindow, reuseModelMeasureOffsets } from './editor/model-measure-window'
import {
  modelViewportPages,
  type ModelViewportBody,
  readModelViewportPage,
  readRetainedModelViewportPage,
} from './editor/model-viewport-layout'
import { locateModelViewportTarget } from './editor/model-viewport-navigation'
import { configureLayoutEnvironment } from './model-layout-environment'
import {
  INITIAL_LAYOUT_BLOCKS,
  type LayoutAncestor,
  type LayoutAppearance,
  type LayoutInputBlock,
  type LayoutRequest,
  type LayoutResponse,
  type WireLayout,
  type WirePageSettings,
} from './model-layout-protocol'
import type { ModelFlowSource } from './pagination-model'
import { sameLayoutValue, sameRemeasurePlan, type ModelLayoutSeed } from './pagination-model-edit'
import {
  paginateModelDocument,
  paginateTablePrefix,
  type ModelPageSettings,
} from './pagination-model-layout'
import { selectRowFills } from './pagination-model-tail'
import { hasRetainedTableTracks } from './pagination-table-tracks'
import { MeasurementRecords } from './pagination-measurement-records'
import type { BlockPlan } from './pagination-plan'
import type { BlockMeta } from './pagination-types'

type Init = Extract<LayoutRequest, { type: 'init' }>
type Begin = Extract<LayoutRequest, { type: 'begin' }>
type Read = Extract<LayoutRequest, { type: 'page' | 'locate' }>
type Layout = Awaited<ReturnType<typeof paginateModelDocument>>
interface SourceBlock extends Omit<LayoutInputBlock, 'node'> {
  node: DocumentNode
}
type RevisionPresentation = {
  state: EditorState
  plans: Pick<ReadonlyMap<DocumentNode, BlockPlan>, 'get'>
  meta: ReadonlyMap<number, BlockMeta>
}

function sameLayoutSettings(a: Begin, b: Begin) {
  return (
    a.marginTopPx === b.marginTopPx &&
    a.hasVertical === b.hasVertical &&
    sameLayoutValue(a.settings, b.settings)
  )
}

function sameSourceBlocks(a: SourceBlock[], b: SourceBlock[]) {
  return (
    a.length === b.length &&
    a.every((old, index) => {
      const next = b[index]
      return (
        old === next ||
        (old.node.eq(next.node) &&
          sameLayoutValue(old.plan, next.plan) &&
          sameLayoutValue(old.meta, next.meta))
      )
    })
  )
}

function decorate(el: HTMLElement, a: LayoutAncestor) {
  el.className = a.className
  el.style.cssText = a.style
  if (a.id) el.id = a.id
  for (const [name, value] of Object.entries(a.data ?? {})) {
    if (name.startsWith('data-')) el.setAttribute(name, value)
  }
  if (a.lang) el.lang = a.lang
  if (a.dir) el.dir = a.dir
  if (a.theme) el.dataset.theme = a.theme
  if (el.classList.contains('doc-zoom')) {
    el.style.scale = '1'
    el.style.zoom = '1'
  }
}

/** Reproduce the document cascade and paper geometry without mounting an editable body. */
function createPaper(appearance: LayoutAppearance) {
  decorate(document.documentElement, appearance.html)
  decorate(document.body, appearance.body)
  for (const text of appearance.css) {
    const style = document.createElement('style')
    style.textContent = text
    document.head.append(style)
  }
  let host = document.body
  for (const ancestor of appearance.ancestors) {
    const el = document.createElement(ancestor.tag)
    decorate(el, ancestor)
    host.append(el)
    host = el
  }
  return host
}

function pageSettings({
  evenOddHf,
  titlePg,
  pageNumberFormats,
  ...rest
}: WirePageSettings): ModelPageSettings {
  return {
    ...rest,
    cuts: { evenOddHf, titlePgOf: (i) => titlePg[i], pageNumberFmtOf: (i) => pageNumberFormats[i] },
  }
}

export function runModelLayoutPort(port: MessagePort, disposed: () => void) {
  const send = (reply: LayoutResponse) => port.postMessage(reply)
  const editor = new AuthoredEditor(editorExtensions)
  let init: Init | undefined
  let host: HTMLElement
  let ready: Promise<void> | undefined
  let blocks: SourceBlock[] = []
  let pending:
    | {
        begin: Begin
        inserted: SourceBlock[]
        opening?: Promise<void>
      }
    | undefined
  let run: AbortController | undefined
  const lifetime = new AbortController()
  let fontEpoch = 0
  for (const event of ['loadingdone', 'loadingerror'])
    document.fonts?.addEventListener(
      event,
      () => {
        fontEpoch++
      },
      { signal: lifetime.signal },
    )
  let measurementCache: { settings: WirePageSettings; records: MeasurementRecords } | undefined
  let viewFactories: Pick<EditorProps, 'nodeViews' | 'markViews'> | undefined
  function measurementRecords(settings: WirePageSettings) {
    if (!measurementCache || !sameLayoutValue(settings, measurementCache.settings)) {
      measurementCache = {
        settings,
        records: new MeasurementRecords(() =>
          document.fonts?.status === 'loading' ? undefined : fontEpoch,
        ),
      }
    }
    return measurementCache.records
  }
  let publishedPages = 0
  let revision = -1,
    publication = 0,
    closed = false
  // Keep the prior result across a completed edit as well as an interrupted one.
  // Records belong to this initialized paper only and contain no reader or view.
  const completed: {
    begin: Begin
    items: SourceBlock[]
    layout: Layout
    settings: ModelPageSettings
    keyboardBoundaries: DocumentKeyboardBoundaries
    publication: number
    fontEpoch: number
    natural?: ModelLayoutSeed
    presentation(): RevisionPresentation
    sourceFor(signal: AbortSignal): ModelFlowSource
  }[] = []
  let active:
    | {
        id: number
        layout: Layout
        pages: ReturnType<typeof modelViewportPages>
        fontEpoch: number
        reader: () => ModelFlowSource
      }
    | undefined
  let reading = Promise.resolve()

  function cancel() {
    run?.abort()
    run = undefined
    pending = undefined
    active = undefined
    publishedPages = 0
  }
  function close() {
    if (closed) return
    closed = true
    lifetime.abort()
    cancel()
    editor.destroy()
    port.close()
    disposed()
  }
  function report(error: unknown, rev?: number, request?: number) {
    if (!closed)
      send({
        type: 'error',
        revision: rev,
        request,
        message: error instanceof Error ? error.message : String(error),
        aborted: error instanceof DOMException && error.name === 'AbortError',
      })
  }

  const revisedGridPlans = new WeakMap<DocumentNode, BlockPlan>()
  function createRevision(
    begin: Begin,
    items: SourceBlock[],
    gridBase?: (typeof completed)[number],
    tablePrefix = false,
  ) {
    const environment = init!.environment,
      settings = gridBase?.settings ?? pageSettings(begin.settings)
    const base = gridBase?.presentation()
    const baseDoc = base?.state.doc
    const pos = begin.gridPos
    let editedState: EditorState | undefined
    if (base && baseDoc && pos !== undefined) {
      const before = baseDoc.child(begin.from)
      const next = items[begin.from].node
      const tr = base.state.tr
      if (tablePrefix) tr.replaceWith(pos, pos + before.nodeSize, next)
      else
        for (const [key, value] of Object.entries(next.attrs))
          if (!sameLayoutValue(before.attrs[key], value)) tr.setNodeAttribute(pos, key, value)
      const applied = base.state.applyTransaction(tr)
      if (
        applied.transactions[0] === tr &&
        applied.transactions.slice(1).every((t) => !t.docChanged)
      )
        editedState = applied.state
    }
    const doc =
      editedState?.doc ??
      (baseDoc
        ? baseDoc.copy(baseDoc.content.replaceChild(begin.from, items[begin.from].node))
        : editor.schema.topNodeType.createChecked(
            null,
            items.map((b) => b.node),
          ))
    if (baseDoc && !tablePrefix) reuseModelMeasureOffsets(baseDoc, doc)
    function prepareRevision(): RevisionPresentation {
      if (base && baseDoc) {
        const old = tablePrefix ? items[begin.from].plan : base.plans.get(baseDoc.child(begin.from))
        const node = doc.child(begin.from)
        if (old) revisedGridPlans.set(node, { ...old, node, pos: pos! })
        const state = editedState ?? EditorState.create({ doc, plugins: base.state.plugins })
        editor.view.updateState(state)
        return { ...base, state }
      }
      const plugins = editor.extensionManager.plugins.filter(
        (p) => !String(Reflect.get(p, 'key')).startsWith('clearDocument$'),
      )
      const state = EditorState.create({ doc, plugins })
      editor.view.updateState(state)
      const plans = new Map<DocumentNode, BlockPlan>(),
        meta = new Map<number, BlockMeta>()
      doc.forEach((node, pos, ordinal) => {
        const data = items[ordinal]
        if (data.plan) plans.set(node, { ...data.plan, pos, node })
        if (data.meta && typeof node.attrs.docxIndex === 'number')
          meta.set(node.attrs.docxIndex, data.meta)
      })
      return {
        state,
        plans: { get: (node) => plans.get(node) ?? revisedGridPlans.get(node) },
        meta,
      }
    }
    let presentation: ReturnType<typeof prepareRevision> | undefined
    const getPresentation = () => (presentation ??= prepareRevision())
    function sourceFor(signal: AbortSignal): ModelFlowSource {
      signal.throwIfAborted()
      const { state, plans, meta } = getPresentation()
      if (editor.state !== state) editor.view.updateState(state)
      viewFactories ??= {
        nodeViews: editor.extensionManager.nodeViews,
        markViews: editor.extensionManager.markViews,
      }
      return {
        doc,
        signal,
        tableTracks: true,
        records: measurementRecords(begin.settings),
        plans,
        metaOf: (idx) => meta.get(idx),
        marginTopPx: begin.marginTopPx,
        hasVertical: begin.hasVertical,
        window: createModelMeasureWindow(host, state, {
          attributes: init!.appearance.pageAttributes,
          ...viewFactories,
        }),
        prepare: createModelMeasurePreparation({
          source: state,
          sections: settings.sections,
          geoms: settings.geoms,
          plans,
          balanced: environment.balanceDbcsSpacing === true,
          modernLayout: (environment.compatibilityMode ?? 0) >= 15,
          layoutOnlyImages: true,
          previousDocument: tablePrefix ? undefined : baseDoc,
          signal,
        }),
      }
    }
    return { doc, settings, sourceFor, getPresentation }
  }

  async function publish(
    begin: Begin,
    signal: AbortSignal,
    layout: Layout,
    settings: ModelPageSettings,
    sourceFor: (signal: AbortSignal) => ModelFlowSource,
    partial: boolean,
    keyboardBoundaries?: DocumentKeyboardBoundaries,
    preparedPages?: WireLayout['preparedPages'],
    basePublication?: number,
    measuredSource?: ModelFlowSource,
  ) {
    signal.throwIfAborted()
    const pages = modelViewportPages(layout, settings, init!.fallback)
    if (partial) pages.pop()
    if (partial && pages.length <= publishedPages) return
    let reader: ModelFlowSource | undefined
    const readSource = () => (reader ??= sourceFor(signal))
    if (
      !partial &&
      begin.visiblePages?.length &&
      layout.paint &&
      document.fonts?.status !== 'loading'
    ) {
      const source = measuredSource ?? readSource()
      // Publish the page cuts together with the visible portions that can be
      // projected from this measurement. Scrolling still reads new pages on demand.
      const fragments = await Promise.all(
        begin.visiblePages.map(async (index) => {
          const page = pages[index]
          if (!page) return
          const body = await readRetainedModelViewportPage(
            source,
            layout,
            page,
            init!.mirrorMargins,
          )
          if (!('unavailable' in body)) return { index, body }
        }),
      )
      signal.throwIfAborted()
      preparedPages = fragments.filter((page) => page !== undefined)
    }
    publishedPages = pages.length
    active = {
      id: ++publication,
      layout,
      pages,
      fontEpoch,
      reader: readSource,
    }
    // Keep row measurements with the solver. The viewport reads composed page
    // fragments and caret positions from the active layout on demand.
    const {
      document: _doc,
      out,
      paint: _paint,
      blocks,
      retainedTail,
      retainedPrefix,
      ...geometry
    } = layout
    const {
      lineRequests: _requests,
      preParity: _preParity,
      restartPoints: _starts,
      ...output
    } = out
    const delta = !partial && basePublication !== undefined
    const tail = delta ? retainedTail : undefined
    const prefix = delta ? retainedPrefix : undefined
    const from = prefix?.top ?? -Infinity
    const to = tail ? out.stoppedAtSection!.top : Infinity
    const changed = <T extends { blockTop: number }>(patches: T[] | undefined) =>
      patches?.filter((patch) => patch.blockTop >= from && patch.blockTop < to)
    const wireOutput =
      prefix || tail
        ? {
            ...output,
            rowFills: changed(output.rowFills),
            rowSplits: changed(output.rowSplits),
            floatVShifts: changed(output.floatVShifts),
            floatPullUps: changed(output.floatPullUps),
            floatCarries: changed(output.floatCarries),
            floatFlows: changed(output.floatFlows),
            floatSplits: changed(output.floatSplits),
            oversizeClips: changed(output.oversizeClips),
          }
        : output
    send({
      type: 'layout',
      revision: begin.revision,
      publication,
      partial,
      ...(prefix && { retainedPrefix: { ...prefix, publication: basePublication! } }),
      ...(tail && { retainedTail: { ...tail, publication: basePublication! } }),
      layout: {
        ...geometry,
        ...((prefix || tail) && {
          cuts: geometry.cuts.slice(prefix?.pages ?? 0, tail?.page),
          slices: geometry.slices.slice(prefix?.pages ?? 0, tail?.page),
          rowFills: selectRowFills(geometry.rowFills, prefix?.position, tail?.position),
        }),
        blocks: (prefix || tail ? blocks.slice(prefix?.block ?? 0, tail?.block) : blocks).map(
          ({ tableLines: _lines, tableRows: _rows, rowPlan: _plan, ...box }) => box,
        ),
        out: wireOutput,
        keyboardBoundaries,
        preparedPages,
      },
    })
  }

  async function solveOpening(begin: Begin, items: SourceBlock[], signal: AbortSignal) {
    await ready
    signal.throwIfAborted()
    performance.mark('open-v2:opening:begin')
    const { settings, sourceFor } = createRevision(begin, items)
    const prefixSettings = { ...settings, endnotes: [] }
    const source = sourceFor(signal)
    try {
      const layout = await paginateModelDocument(source, prefixSettings, undefined, undefined, {
        retainPaint: true,
      })
      const pages = modelViewportPages(layout, prefixSettings, init!.fallback)
      if (pages.length < 2 || layout.cuts[0]?.blank) return
      const body = await readModelViewportPage(source, layout, pages[0], init!.mirrorMargins)
      if ('unavailable' in body) return
      performance.mark('open-v2:opening:done')
      await publish(begin, signal, layout, prefixSettings, sourceFor, true, undefined, [
        { index: 0, body },
      ])
    } finally {
      source.window.destroy()
    }
  }

  async function solve(
    begin: Begin,
    items: SourceBlock[],
    signal: AbortSignal,
    replaced?: SourceBlock[],
  ) {
    await ready
    signal.throwIfAborted()
    const gridBase =
      begin.gridPos === undefined
        ? undefined
        : completed.find(
            (entry) =>
              entry.items === replaced &&
              entry.fontEpoch === fontEpoch &&
              sameLayoutSettings(entry.begin, begin),
          )
    const hit = completed.findIndex(
      (entry) =>
        entry.fontEpoch === fontEpoch &&
        sameLayoutSettings(entry.begin, begin) &&
        (begin.gridPos === undefined || entry.items[begin.from]?.node.eq(items[begin.from].node)) &&
        sameSourceBlocks(entry.items, items),
    )
    if (hit >= 0) {
      const entry = completed[hit]
      await publish(
        begin,
        signal,
        entry.layout,
        entry.settings,
        entry.sourceFor,
        false,
        entry.keyboardBoundaries,
      )
      completed.splice(hit, 1)
      completed.unshift({ ...entry, begin, items, publication })
      return
    }
    async function measureEditPrefix() {
      if (
        !gridBase?.natural ||
        begin.gridPos === undefined ||
        begin.basePublication !== gridBase.publication ||
        !begin.visiblePages?.length ||
        begin.hasVertical ||
        document.fonts?.status === 'loading'
      )
        return
      const gridPos = begin.gridPos
      const { layout: previous, settings } = gridBase
      const oldTable = gridBase.natural.flow.blocks.find(({ sourcePos }) => sourcePos === gridPos)
      if (!oldTable || !hasRetainedTableTracks(oldTable)) return
      const current = modelViewportPages(previous, settings, init!.fallback)
      const lastPage = Math.max(...begin.visiblePages)
      if (
        begin.visiblePages.some((index) => {
          const cut = previous.cuts[current[index]?.cutIndex]
          return !cut || cut.blank || !!cut.regions || cut.floats.length > 0
        })
      )
        return
      const next = previous.cuts[current[lastPage].cutIndex + 1]
      if (
        !next ||
        previous.blocks[next.lead.block]?.sourcePos !== gridPos ||
        next.lead.row === undefined ||
        (settings.geoms[next.section]?.cols ?? 1) > 1 ||
        settings.sections[next.section]?.settings.vAlign === 'bottom' ||
        settings.sections[next.section]?.settings.vAlign === 'center' ||
        hasLineNumbering(settings.sections)
      )
        return
      const table = items[begin.from]
      const rows = table.plan?.rowPlan
      if (!rows || table.node.attrs.tblAutoFit !== 'fixed') return
      const map = TableMap.get(table.node)
      if (map.problems?.length) return
      const crossesBoundary = (index: number) =>
        map.map
          .slice(index * map.width, (index + 1) * map.width)
          .some((cell, col) => cell === map.map[(index - 1) * map.width + col])
      // Keep the successor row and its following row intact. The last measured
      // row supplies the closing border without becoming part of the visible cut.
      let rowCount = next.lead.row + 3
      while (rowCount < map.height && (crossesBoundary(rowCount) || rows[rowCount - 1]?.keepNext))
        rowCount++
      if (rowCount >= map.height) return
      const size = table.node.content.content
        .slice(0, rowCount)
        .reduce((n, row) => n + row.nodeSize, 0)
      const node = table.node.copy(table.node.content.cut(0, size))
      const revised = items.slice()
      revised[begin.from] = {
        ...table,
        node,
        plan: table.plan && { ...table.plan, rowPlan: table.plan.rowPlan?.slice(0, rowCount) },
      }
      const range = createRevision(begin, revised, gridBase, true)
      const source = range.sourceFor(signal)
      try {
        const layout = await paginateTablePrefix(
          source,
          range.settings,
          gridBase.natural,
          gridBase.layout,
          {
            index: begin.from,
            pos: gridPos,
            measuredRows: rowCount,
            paintFromBlock:
              previous.cuts[current[Math.min(...begin.visiblePages)].cutIndex].lead.block,
            tableBlock: next.lead.block,
          },
        )
        if (!layout) return
        const pages = modelViewportPages(layout, range.settings, init!.fallback)
        const witness = layout.cuts[(pages[lastPage]?.cutIndex ?? layout.cuts.length) + 1]
        if (
          !witness ||
          layout.blocks[witness.lead.block]?.sourcePos !== gridPos ||
          (witness.lead.row ?? rowCount) >= rowCount - 1
        )
          return
        const bodies = await Promise.all(
          begin.visiblePages.map((index) =>
            readRetainedModelViewportPage(source, layout, pages[index], init!.mirrorMargins),
          ),
        )
        const end = gridPos + node.nodeSize
        const fullEnd = gridPos + table.node.nodeSize
        const authoredRange = (content: ModelViewportBody['content']) => ({
          ...content,
          blocks: content.blocks.map((block) =>
            block.from === gridPos && block.to === end ? { ...block, to: fullEnd } : block,
          ),
          decorations: content.decorations.map((decoration) => ({
            ...decoration,
            to: decoration.from === gridPos && decoration.to === end ? fullEnd : decoration.to,
            through: decoration.through === end ? fullEnd : decoration.through,
          })),
        })
        const preparedPages: NonNullable<WireLayout['preparedPages']> = []
        for (const [i, index] of begin.visiblePages.entries()) {
          const body = bodies[i]
          if ('unavailable' in body || !sameLayoutValue(current[index], pages[index])) return
          preparedPages.push({
            index,
            body: {
              ...body,
              content: authoredRange(body.content),
              repeatedHeader: body.repeatedHeader && {
                ...body.repeatedHeader,
                content: authoredRange(body.repeatedHeader.content),
              },
            },
          })
        }
        send({
          type: 'grid-paint',
          revision: begin.revision,
          basePublication: gridBase.publication,
          pages: preparedPages,
        })
      } finally {
        source.window.destroy()
      }
    }
    try {
      await measureEditPrefix()
    } catch {
      // A fresh pagination of the committed document can still complete.
      signal.throwIfAborted()
    }
    const { settings, sourceFor, getPresentation } = createRevision(begin, items, gridBase)
    const source = sourceFor(signal)
    try {
      const previous = gridBase ?? completed[0]
      // An unedited node can receive different contextual spacing or note metadata.
      const compatible =
        previous &&
        previous.fontEpoch === fontEpoch &&
        sameLayoutSettings(previous.begin, begin) &&
        previous.items.length === items.length &&
        (gridBase ||
          previous.items.every(
            (old, i) =>
              old === items[i] ||
              (sameLayoutValue(old.meta, items[i].meta) &&
                sameRemeasurePlan(old.node, items[i].node, old.plan, items[i].plan)),
          ))
      let natural: ModelLayoutSeed | undefined
      const complete = await paginateModelDocument(
        source,
        settings,
        {
          previous: compatible ? previous.natural : undefined,
          completed: compatible ? previous.layout : undefined,
          gridEdit:
            gridBase && begin.gridPos !== undefined
              ? { index: begin.from, pos: begin.gridPos }
              : undefined,
          remember(next) {
            if (!signal.aborted) natural = next
          },
        },
        begin.prefix
          ? (layout) => publish(begin, signal, layout, settings, sourceFor, true)
          : undefined,
        { retainPaint: true },
      )
      const keyboardBoundaries = await measureLayoutKeyboardBoundaries(
        { ...source, rowFills: complete.rowFills },
        complete,
        settings,
      )
      await publish(
        begin,
        signal,
        complete,
        settings,
        sourceFor,
        false,
        keyboardBoundaries,
        undefined,
        gridBase?.publication === begin.basePublication ? begin.basePublication : undefined,
        source,
      )
      completed.unshift({
        begin,
        items,
        layout: complete,
        settings,
        natural,
        keyboardBoundaries,
        publication,
        fontEpoch,
        presentation: getPresentation,
        sourceFor,
      })
      if (completed.length > 2) completed.pop()
    } finally {
      source.window.destroy()
    }
  }

  async function read(message: Read) {
    const current = active
    if (!current || current.id !== message.publication || revision !== message.revision)
      throw new DOMException('Layout publication has been superseded', 'AbortError')
    const { layout, pages } = current
    const reader = current.reader()
    if (message.type === 'page') {
      const page = pages[message.index]
      if (!page) throw new RangeError('Unknown document page')
      const body = await readModelViewportPage(
        reader,
        layout,
        page,
        init!.mirrorMargins,
        undefined,
        current.fontEpoch === fontEpoch && document.fonts?.status !== 'loading',
      )
      reader.signal.throwIfAborted()
      send({ ...message, body })
    } else {
      const target = await locateModelViewportTarget(
        reader,
        layout,
        pages,
        message.position,
        message.active,
      )
      reader.signal.throwIfAborted()
      send({ ...message, target })
    }
  }

  function accept(message: LayoutRequest) {
    if (message.type === 'close') {
      close()
      return
    }
    if (message.type === 'init') {
      if (init) throw new Error('Document layout already initialized')
      init = message
      host = createPaper(init.appearance)
      ready = configureLayoutEnvironment(editor, init.environment)
      void ready.catch((e) => report(e))
      return
    }
    if (!init) throw new Error('Document layout is missing its presentation')
    if (message.type === 'begin') {
      if (message.revision <= revision) throw new Error('Document revision must advance')
      cancel()
      revision = message.revision
      if (
        !Number.isInteger(message.from) ||
        !Number.isInteger(message.remove) ||
        message.from < 0 ||
        message.remove < 0 ||
        message.from + message.remove > blocks.length
      )
        throw new RangeError('Invalid source block interval')
      pending = { begin: message, inserted: [] }
      run = new AbortController()
      return
    }
    if (message.type === 'page' || message.type === 'locate') {
      reading = reading
        .then(() => read(message))
        .catch((e) => report(e, message.revision, message.request))
      return
    }
    if (message.revision !== revision) return
    if (message.type === 'cancel') {
      cancel()
      return
    }
    if (!pending || !run) throw new Error('Missing source block interval')
    const { signal } = run
    if (message.type === 'append') {
      for (const block of message.blocks) {
        if ('gridAttrs' in block) {
          const { begin, inserted } = pending
          const current = blocks[begin.from]
          if (
            begin.gridPos === undefined ||
            begin.remove !== 1 ||
            inserted.length ||
            current?.node.type.spec.tableRole !== 'table'
          )
            throw new Error('Invalid table grid update')
          inserted.push({
            ...current,
            node: current.node.type.create(
              block.gridAttrs,
              current.node.content,
              current.node.marks,
            ),
          })
        } else {
          const { node, ...props } = block
          pending.inserted.push({ ...props, node: editor.schema.nodeFromJSON(node) })
        }
      }
      const { begin, inserted } = pending
      if (
        begin.prefix &&
        begin.from === 0 &&
        !pending.opening &&
        inserted.length >= INITIAL_LAYOUT_BLOCKS
      ) {
        // The source sender can resume after the opening attempt publishes or skips its page.
        pending.opening = solveOpening(begin, inserted.slice(0, INITIAL_LAYOUT_BLOCKS), signal)
          .catch(() => {
            /* The full solve below remains authoritative. */
          })
          .then(() => {
            if (!signal.aborted) send({ type: 'opening-complete', revision: begin.revision })
          })
      }
    } else {
      const { begin, inserted, opening } = pending
      pending = undefined
      const replaced = blocks
      blocks = blocks.slice(0, begin.from).concat(inserted, blocks.slice(begin.from + begin.remove))
      if (message.following) {
        const { index, plan } = message.following
        if (!blocks[index]) throw new RangeError('Unknown following layout block')
        blocks[index] = { ...blocks[index], plan }
      }
      const items = blocks
      const calculation = begin.settings.openingOnly
        ? (opening ?? solveOpening(begin, items, signal)).then(() => {
            if (!signal.aborted) send({ type: 'source-accepted', revision: begin.revision })
          })
        : Promise.resolve(opening).then(() => solve(begin, items, signal, replaced))
      void calculation.catch((e) => {
        if (!signal.aborted) report(e, begin.revision)
      })
    }
  }
  port.onmessage = ({ data }: MessageEvent<LayoutRequest>) => {
    try {
      accept(data)
    } catch (e) {
      report(
        e,
        'revision' in data ? data.revision : undefined,
        'request' in data ? data.request : undefined,
      )
    }
  }
  port.onmessageerror = () => {
    report(new Error('Unreadable document layout message'))
    close()
  }
  port.addEventListener('close', close, { once: true })
  port.start()
  send({ type: 'ready' })
  return close
}
