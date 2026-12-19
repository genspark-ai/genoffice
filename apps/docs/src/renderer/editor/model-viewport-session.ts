import type { Block, SectionSettings } from '@genoffice/docx-engine'
import type { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection, type EditorState, type Transaction } from '@tiptap/pm/state'
import { dropPoint } from '@tiptap/pm/transform'
import { readHostedTextBoundary, type DocumentBoundaryMove } from './document-keyboard-boundary'
import type { WireLayout } from '../model-layout-protocol'
import type { EditorView } from '@tiptap/pm/view'
import { isPhasedContentPending } from '../phased-content'
import { pageMargins } from '../page-margins'
import { effectiveBottomPx, effectiveTopPx } from '../pagination-sections'
import { sectionPageCounts } from '../pagination-slices'
import { alignJoinedParagraphs } from '../pagination-measure'
import { paginationGapsKey, setPageGaps } from './pagination-gaps'
import { connectModelLayout, layoutAppearance } from '../model-layout-client'
import type { ModelLayoutReservation } from '../model-layout-port'
import type { ModelLayoutEnvironment } from '../model-layout-environment'
import { displayedCanvasScale } from '../canvas-scale'
import { PRINT_CANVAS_PARKED, PRINT_CANVAS_RESUMED } from '../print-capture'
import {
  sameLayoutValue,
  sameLocalFlowInputs,
  type LocalFlowInputs,
  type ModelLayoutSeed,
} from '../pagination-model-edit'
import type { ModelFlowSource, PreparedModelWindow } from '../pagination-model'
import { mapPlanElements, type PlanOf } from '../pagination-plan'
import type { ModelRowFills } from '../pagination-model-tables'
import { MeasurementRecords } from '../pagination-measurement-records'
import {
  paginateModelDocument,
  sameModelPageSettings,
  type ModelPageSettings,
} from '../pagination-model-layout'
import { markGridPublication } from '../pagination-model-tail'
import type { AuthoredDocument } from './authored-document'
import {
  applyTocPageDisplays,
  measuredHeadingPages,
  refreshOutputToc,
  tocBookmarkPages,
  type TocGeometry,
} from './toc-refresh'
import type { DocumentPageOverview } from './document-presentation'
import { locateModelViewportTarget } from './model-viewport-navigation'
import { COMMIT_GEOMETRY, HOLD_GEOMETRY_PAINT, type GeometryPaintHold } from './geometry-edit'
import { mapPictureRange } from './picture-layout'
import type { FloatingPicturePaper, ImageParagraphAnchor } from './extensions'
import { tableGridEdit, type TableGridEdit } from './table-sizing'
import type { TableMoveStart } from './table-handle'
import { changesOnlyTableGeometry, needsGeometryPublication } from './viewport-editing'
import { installViewportPointerSelection } from './viewport-pointer-selection'
import { copyViewportTableHeader, type ViewportTableHeaderCopy } from './viewport-table-header'
import type { LayoutBox } from './viewport-fragments'
import type { ViewportContent } from './viewport-layout'
import { afterInitialViewportPaint } from './viewport-first-paint'
import { projectEditorDecorations } from './viewport-decorations'
import { clearMarginAnnotations, readMarginDrafts, type MarginDrafts } from './margin-annotations'
import { paintPaperLineNumbers } from './line-numbers'
import { publishModelPageStories } from './model-viewport-stories'
import type { DocsImagePageRect } from '../../shared/document-query'
import { registerModelImageReader, renderedImageBounds } from '../runtime/image-page-layout'
import {
  modelViewportPages,
  modelViewportLineNumbers,
  readModelViewportPage,
  readPreparedModelViewportPage,
  type ModelViewportBody,
  type ModelViewportPage,
  type ModelViewportReadCache,
} from './model-viewport-layout'
import {
  createViewportSurface,
  type ViewportRangeRequest,
  type ViewportSurface,
} from './viewport-surface'

export type NativeBodyTarget =
  | { selection: EditorState['selection'] }
  | { page: number }
  | { keyboardBoundary: DocumentBoundaryMove }

export interface ViewportAnchor {
  position: number
  screenOffset: number
  document: EditorState['doc']
}

/** Attach a viewport anchor to the equivalent drawing in another revision. */
export function rebindViewportAnchor(
  anchor: ViewportAnchor,
  document: EditorState['doc'],
): ViewportAnchor | undefined {
  if (anchor.document === document) return anchor
  const drawing = anchor.document.nodeAt(anchor.position)
  if (drawing && document.nodeAt(anchor.position)?.eq(drawing)) return { ...anchor, document }
}

/** Keep an anchored view through edits that retain the selected drawing. */
export function mapViewportAnchor(
  anchor: ViewportAnchor,
  transactions: readonly Transaction[],
  state: EditorState,
): ViewportAnchor | undefined {
  const before = transactions[0]?.before
  if (!before || !rebindViewportAnchor(anchor, before)) return
  let position = anchor.position
  for (const tr of transactions) {
    const mapped = tr.mapping.mapResult(position, 1)
    if (mapped.deleted) return
    position = mapped.pos
  }
  if (!(state.selection instanceof NodeSelection) || state.selection.from !== position) return
  return { ...anchor, position, document: state.doc }
}

type Layout = Awaited<ReturnType<typeof paginateModelDocument>> &
  Pick<WireLayout, 'keyboardBoundaries'>
type Publication = {
  partial: boolean
  atomicGrid?: boolean
  fontEpoch: number
  layout: Layout
  pages: ModelViewportPage[]
  lineNumbers?: ReturnType<typeof modelViewportLineNumbers>
  signal: AbortSignal
  onPresented?: () => void
  readPage(index: number): ReturnType<typeof readModelViewportPage>
  locate(position: number, active?: number): ReturnType<typeof locateModelViewportTarget>
  localBoundary?(edge: 'start' | 'end'): number | null
  sectionCounts: number[]
  settings: ModelPageSettings
}

/** A paper-settings change invalidates a publication even when the model is identical. */
export function completedOutputLayout<T extends { document: EditorState['doc'] }>(
  publication: { layout: T; partial: boolean; signal: AbortSignal } | undefined,
  doc: EditorState['doc'],
): T | undefined {
  return publication &&
    !publication.signal.aborted &&
    !publication.partial &&
    publication.layout.document === doc
    ? publication.layout
    : undefined
}
type PageMount = {
  root: HTMLElement
  paper: HTMLElement
  body: HTMLElement
  stories: HTMLElement
  surface: ViewportSurface
  publication: number
  shown?: {
    revision: number
    publication: number
    state: EditorState
    body: ModelViewportBody
    content: ViewportContent
    staged: boolean
  }
  clip?: Pick<ModelViewportPage, 'top' | 'left' | 'width' | 'height'>
  repeat?: {
    layer: HTMLElement
    surface?: ViewportSurface
    copy?: {
      from: number
      canvas: LayoutBox
      box: LayoutBox
      replica: ViewportTableHeaderCopy
      refreshPending?: boolean
    }
  }
}
type PaintAnnotations = (
  page: HTMLElement,
  index: number,
  surface: ViewportSurface,
  drafts: MarginDrafts,
) => void
function clipPage(
  layer: HTMLElement,
  page: ModelViewportPage,
  clip: { top: number; left: number; width: number; height: number },
) {
  layer.style.clipPath = `inset(${clip.top - page.top}px ${page.left + page.width - clip.left - clip.width}px ${page.top + page.height - clip.top - clip.height}px ${clip.left - page.left}px)`
}
function removePage(mount: PageMount) {
  mount.repeat?.surface?.destroy()
  mount.repeat?.copy?.replica.destroy()
  mount.surface.destroy()
  mount.root.remove()
}

export interface ModelViewportOptions {
  owner: AuthoredDocument
  host: HTMLElement
  scroller: HTMLElement
  source(
    state: EditorState,
    host: HTMLElement,
    signal: AbortSignal,
    purpose?: 'output',
  ): ModelFlowSource
  isolated?: {
    environment: ModelLayoutEnvironment
    attributes: Record<string, string>
    source(
      state: EditorState,
      grid?: TableGridEdit,
    ): Pick<ModelFlowSource, 'doc' | 'plans' | 'metaOf' | 'marginTopPx' | 'hasVertical'>
  }
  settings(): ModelPageSettings
  /** Dependencies read by the renderer outside the solver's paper settings. */
  layoutContext?: readonly unknown[]
  fallback: SectionSettings
  mirrorMargins: boolean
  tocSource?: readonly Pick<Block, 'docxIndex' | 'bookmarks' | 'hiddenBookmarks'>[]
  firstPageFloats?(): HTMLElement[]
  paintPaper?(
    page: ModelViewportPage,
    cut: Layout['cuts'][number],
    total: number,
    sectionPages: number,
  ): DocumentFragment
  onPages?(pages: ModelViewportPage[]): void
  onLayout(layout: Layout, pages: ModelViewportPage[]): void
  onUnavailable?(page: number, reason: string, reveal?: NativeBodyTarget): void
  onError(error: unknown): void
}

export interface CapturedOutputBody {
  view: EditorView
  blockPlans?(view: EditorView): PlanOf
  refreshToc?: (geometry: TocGeometry, fills?: ModelRowFills) => boolean
  destroy(): void
}

/** Reproduce the document CSS ancestry outside the scrollable flow. The visible
 * document keeps its zoom and scroll position while the reader measures at 100%. */
export function measurementHost(host: HTMLElement, scroller: HTMLElement) {
  const chain: HTMLElement[] = []
  for (
    let el: HTMLElement | null = host.classList.contains('page-wrap') ? host : host.parentElement;
    el && el !== scroller;
    el = el.parentElement
  )
    if (!el.hasAttribute('data-model-measure')) chain.push(el)
  if (!scroller.contains(host))
    throw new Error('Document viewport must be inside the Docs scroller')
  const root = host.ownerDocument.createElement('div')
  root.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none'
  root.setAttribute('inert', '')
  root.setAttribute('aria-hidden', 'true')
  root.dataset.modelMeasure = ''
  let parent: HTMLElement = root
  for (const el of chain.reverse()) {
    const replica = el.cloneNode(false) as HTMLElement
    replica.removeAttribute('id')
    replica.removeAttribute('data-model-viewport')
    replica.removeAttribute('aria-busy')
    if (el.classList.contains('doc-zoom')) {
      replica.style.scale = '1'
      replica.style.zoom = '1'
    }
    parent.append(replica)
    parent = replica
  }
  scroller.append(root)
  return { root, host: parent }
}

/** Materialize this revision in document order, with the same node views,
 * section widths and typography used to measure the editable document. */
export async function captureModelOutputBody(
  options: Pick<ModelViewportOptions, 'host' | 'scroller' | 'source' | 'firstPageFloats'> & {
    editor: Editor
  },
  state: EditorState,
  signal: AbortSignal,
  fills?: ModelFlowSource['rowFills'],
  toc?: {
    dirty: boolean
    source: NonNullable<ModelViewportOptions['tocSource']>
  },
): Promise<CapturedOutputBody> {
  signal.throwIfAborted()
  const paper = measurementHost(options.host, options.scroller)
  // The serializer reads computed visibility. The paper is already offscreen.
  paper.root.style.removeProperty('visibility')
  // Chromium supplies inherited line breaking on editing hosts. Reproduce it
  // on the inert parent so the projected ProseMirror view itself stays read-only.
  paper.host.contentEditable = String(options.editor.options.editable)
  let source: ModelFlowSource | undefined
  const destroy = () => {
    signal.removeEventListener('abort', destroy)
    try {
      source?.window.destroy()
    } finally {
      paper.root.remove()
    }
  }
  try {
    source = options.source(state, paper.host, signal, 'output')
    const mounted = source.window.render(0, state.doc.childCount)
    const floats = options.firstPageFloats?.()
    const gaps = paginationGapsKey.get(state)
    if (floats?.length && gaps) {
      const view = mounted.view
      view.updateState(view.state.reconfigure({ plugins: [...view.state.plugins, gaps] }))
      setPageGaps(view, [], { els: floats, key: 'output' })
    }
    await source.prepare(mounted, fills)
    signal.throwIfAborted()
    mounted.view.dom.classList.remove('measuring-natural', 'measuring-columns')
    alignJoinedParagraphs(mounted.view.dom, 1, mounted.view)
    const styles = options.editor.storage.listNumbering?.styles
    const refreshToc =
      toc &&
      ((geometry: TocGeometry) =>
        refreshOutputToc(mounted.view, geometry, toc.source, styles, toc.dirty, true))
    signal.addEventListener('abort', destroy, { once: true })
    // Float placement belongs to the source revision. The projection carries
    // its decorations but does not own the editable float-position plugin.
    const { plans, doc } = source
    return {
      view: mounted.view,
      blockPlans: plans && ((view) => mapPlanElements(doc, plans, view)),
      refreshToc,
      destroy,
    }
  } catch (error) {
    destroy()
    throw error
  }
}

export function startModelViewport(
  options: ModelViewportOptions,
  initialLayout?: ModelLayoutReservation,
) {
  const { host, scroller, owner } = options
  // Tiptap creates new factories on every read. The owner and its extension
  // configuration live for this session, so every paper uses the same factories.
  const nodeViews = owner.editor.extensionManager.nodeViews
  const initialAttributes = owner.editor.options.editorProps.attributes
  const bodyAttributes = {
    class: 'tiptap doc-page',
    spellcheck:
      (typeof initialAttributes === 'function'
        ? initialAttributes(owner.read().state)
        : initialAttributes
      )?.spellcheck ?? 'true',
  }
  const lifetime = new AbortController()
  const win = host.ownerDocument.defaultView!
  const app = host.closest('.app')
  let handingOffPaint = false
  let geometryPaint: GeometryPaintHold | undefined
  const finishGeometryPaint = () => {
    geometryPaint?.release()
    geometryPaint = undefined
  }
  const canvasParked = () => handingOffPaint || app?.hasAttribute('data-pv-exporting') === true
  const presentation = (
    next: ModelViewportOptions,
    isolated: NonNullable<ModelViewportOptions['isolated']>,
  ) => ({
    environment: isolated.environment,
    appearance: layoutAppearance(host, isolated.attributes),
    fallback: next.fallback,
    mirrorMargins: next.mirrorMargins,
  })
  const connect = (next: ModelViewportOptions, port?: MessagePort) =>
    next.isolated ? connectModelLayout(presentation(next, next.isolated), port) : undefined
  let remote = connect(options, options.isolated ? initialLayout?.take() : undefined)
  let measure = remote ? undefined : measurementHost(host, scroller)
  let foreground = remote ? undefined : measurementHost(host, scroller)
  const canvas = host.ownerDocument.createElement('div')
  canvas.style.cssText = 'position:relative;margin-inline:auto'
  host.append(canvas)
  const canvasScale = () => displayedCanvasScale(canvas.closest<HTMLElement>('.doc-zoom'))
  let paintAnnotations: PaintAnnotations | undefined
  const marginDrafts: MarginDrafts = { replies: new Map(), edits: new Map() }
  let revision = -1
  let seed: ModelLayoutSeed | undefined
  let previousLocal:
    | {
        layout: Layout
        inputs: LocalFlowInputs
        settings: ModelPageSettings
        fontEpoch: number
        dpr: number
        width: number
        height: number
      }
    | undefined
  let measurementCache:
    | {
        settings: ModelPageSettings
        dpr: number
        width: number
        height: number
        records: MeasurementRecords
      }
    | undefined
  const fonts = host.ownerDocument.fonts
  let fontEpoch = 0
  for (const event of ['loading', 'loadingdone', 'loadingerror'])
    fonts.addEventListener(
      event,
      () => {
        fontEpoch++
      },
      { signal: lifetime.signal },
    )
  let editTimer = 0
  let foregroundOutputs = 0
  let outputIdle: Promise<void> | undefined
  let finishOutput: (() => void) | undefined
  let completeLayout: (() => Promise<void>) | undefined
  let publication = 0
  let generation = 0
  let disposed = false
  let controller: AbortController | undefined
  let painting = false
  let initialPresented = false
  let pending = false
  let visiblePages: number[] | undefined
  let scheduled = 0
  let idlePreparation: number | undefined
  const failedPreparation = new WeakMap<Publication, Set<number>>()
  let result: Publication | undefined
  // Retain the visible packets from the last accepted grid so an exact history
  // restore can paint while the isolated renderer confirms its pagination.
  let previousGridPaint:
    | {
        document: EditorState['doc']
        settings: ModelPageSettings
        fontEpoch: number
        pages: { index: number; page: ModelViewportPage; body: ModelViewportBody }[]
      }
    | undefined
  let printedPaper:
    | {
        layout: { document: EditorState['doc']; geometry: TocGeometry; fills?: ModelRowFills }
        signal: AbortSignal
        partial: false
      }
    | undefined
  const mounts = new Map<number, PageMount>()
  const stopImageReader = registerModelImageReader(owner.editor, (pos) => {
    const current = result
    if (
      !current ||
      owner.editor.nativeMounted ||
      !completedOutputLayout(current, owner.read().state.doc)
    )
      return null
    let best: DocsImagePageRect | null = null
    let largest = 0
    for (const [index, mount] of mounts) {
      if (mount.root.inert || mount.publication !== publication || mount.body.hidden || !mount.clip)
        continue
      const image = renderedImageBounds(mount.surface.nodeDOM(pos))
      if (!image) continue
      const page = current.pages[index]
      const paper = mount.root.getBoundingClientRect()
      const scale = paper.width / page.width
      if (!(scale > 0)) continue
      const leftPx = (image.left - paper.left) / scale
      const topPx = (image.top - paper.top) / scale
      const widthPx = image.width / scale
      const heightPx = image.height / scale
      // A clipped copy can share the same source node on another page.
      const clipX = mount.clip.left - page.left
      const clipY = mount.clip.top - page.top
      const x =
        Math.min(leftPx + widthPx, clipX + mount.clip.width, page.width) -
        Math.max(leftPx, clipX, 0)
      const y =
        Math.min(topPx + heightPx, clipY + mount.clip.height, page.height) -
        Math.max(topPx, clipY, 0)
      if (x <= 0 || y <= 0) continue
      const area = x * y
      if (area === largest) best = null
      if (area > largest) {
        largest = area
        best = { pageNumber: index + 1, leftPx, topPx, widthPx, heightPx }
      }
    }
    return best
  })
  const surfaceAt = (target: Element) => {
    for (const { surface } of mounts.values()) {
      if (surface.view?.dom.contains(target)) return surface
    }
  }
  installViewportPointerSelection(canvas, owner, surfaceAt, lifetime.signal)
  let dispatching: number | undefined
  let active: number | undefined
  let sequence = 0
  let navigation:
    | {
        document: EditorState['doc']
        position: number
        page?: number
        focus?: boolean
        revealOnFallback?: boolean
        scrollAlign?: ScrollLogicalPosition
        caretX?: number
        selection: EditorState['selection']
        extend?: boolean
      }
    | undefined
  let navigationSequence = 0
  let endDemand: { doc: EditorState['doc']; top: number } | undefined
  function atScrollEnd() {
    const extent = scroller.scrollHeight - scroller.clientHeight
    return extent > 2 && Math.abs(extent - scroller.scrollTop) <= 2
  }
  function keepScrollEnd() {
    const intent = endDemand
    if (!intent || result?.partial || result?.layout.document !== intent.doc) return
    if (!atScrollEnd() && Math.abs(scroller.scrollTop - intent.top) > 2) {
      endDemand = undefined
      return
    }
    scroller.scrollTop = scroller.scrollHeight
    intent.top = scroller.scrollTop
  }
  function navigate(request: ViewportRangeRequest) {
    const source = owner.read()
    if (request.revision !== source.revision) return
    if (request.reason === 'navigation' || request.reason === 'selection') {
      navigation = {
        document: source.state.doc,
        position: request.target?.from ?? request.selection.head,
        focus: request.focus,
        revealOnFallback: request.revealOnFallback,
        scrollAlign: request.scrollAlign,
        caretX: request.caretX,
        selection: request.selection,
        extend: request.extend,
      }
      navigationSequence++
    }
    schedule()
  }

  function startTableMove(from: number, start: TableMoveStart): (() => void) | undefined {
    const { doc } = owner.read().state
    const table = doc.nodeAt(from)
    if (table?.type.name !== 'docTable') return
    const selection = NodeSelection.create(doc, from)
    const slice = selection.content()
    const originalPaper = paperAtClientY(start.table.top)
    if (!originalPaper) return
    const fragmented = start.rowCount < table.childCount
    const scale = canvasScale()
    const priorIndex = doc.resolve(from).index(0) - 1
    const priorPos = priorIndex < 0 ? undefined : doc.resolve(from).posAtIndex(priorIndex, 0)
    const prior =
      priorPos === undefined
        ? undefined
        : result?.layout.blocks.find((block) => block.sourcePos === priorPos)
    const priorDom =
      priorPos === undefined
        ? undefined
        : mounts.get(originalPaper.index)?.surface.nodeDOM(priorPos)
    const priorBottom =
      !prior?.floated && priorDom instanceof HTMLElement
        ? priorDom.getBoundingClientRect().bottom
        : undefined
    // tblpY specifies the clearance from the preceding flow, whose paragraph
    // margin can already account for part of that distance.
    const anchorY =
      priorBottom === undefined
        ? Math.max(0, Number(table.attrs.tblFloatYTwips ?? 0) / 15)
        : Math.max(0, (start.table.top - priorBottom) / scale)
    const minY =
      priorBottom === undefined ? 0 : Math.min(anchorY, Math.max(0, prior?.marginAfterPx ?? 0))
    const drag = new AbortController()
    const stop = () => drag.abort()
    const events = { capture: true, signal: drag.signal }
    lifetime.signal.addEventListener('abort', stop, { once: true, signal: drag.signal })
    const destinationAt = (event: DragEvent) => {
      const left = start.table.left + event.clientX - start.pointer.x
      const top = start.table.top + event.clientY - start.pointer.y
      const sourcePaper = paperAtClientY(top, originalPaper.index)
      if (!sourcePaper) return
      const startTop = sourcePaper.paperTop + start.table.top - originalPaper.paperTop
      const startLeft = sourcePaper.left + start.table.left - originalPaper.left
      const clampLeft = (paper: FloatingPicturePaper) =>
        Math.max(paper.left, Math.min(left, paper.right - start.table.width))
      // A drag inside the original flow slot moves the table by its outline,
      // including when the pointer is still above the table on the grip.
      const outlinePaper = paperAtClientY(top)
      const inSourceSlot =
        outlinePaper?.index === originalPaper.index &&
        top >= startTop - (anchorY - minY) * scale &&
        top < startTop + start.table.height
      if (!inSourceSlot) {
        // Outside that slot the pointer chooses an insertion point in the
        // document. Display the outline at the same resolved block boundary.
        const paper = paperAtClientY(event.clientY)
        const surface = paper && mounts.get(paper.index)?.surface
        if (!paper || !surface || event.clientX < paper.left || event.clientX > paper.right) return
        const body = surface.clipBounds()
        const insideBody = !body || (event.clientY >= body.top && event.clientY < body.bottom)
        const hit = insideBody
          ? surface.hitTest({
              left: Math.max(paper.marginLeft + 1, Math.min(paper.marginRight - 1, event.clientX)),
              top: event.clientY,
            })
          : null
        const pos =
          hit?.pos ?? surface.pageEdge(event.clientY >= (body?.bottom ?? paper.bodyBottom))
        const destination = pos === undefined ? null : dropPoint(doc, pos, slice)
        if (destination != null && (destination < selection.from || destination > selection.to)) {
          const boundary = surface.nodeDOM(destination)
          return {
            destination,
            left: clampLeft(paper),
            top: boundary instanceof HTMLElement ? boundary.getBoundingClientRect().top : top,
          }
        }
        if (paper.index !== originalPaper.index) return
      }
      const targetLeft = clampLeft(sourcePaper)
      const dy = Math.min(
        top - startTop,
        sourcePaper.bodyBottom -
          startTop -
          (fragmented ? start.firstRowHeight : start.table.height),
      )
      const y = Math.max(minY, anchorY + dy / scale)
      if (Math.abs(targetLeft - startLeft) < 1 && Math.abs(y - anchorY) * scale < 1) return
      return {
        left: targetLeft,
        top: startTop + (y - anchorY) * scale,
        offsets: {
          x: Math.round(((targetLeft - sourcePaper.left) / scale) * 15),
          y: Math.round(y * 15),
          sideClearance: Math.ceil(((sourcePaper.right - sourcePaper.left) / scale) * 15),
        },
      }
    }
    const submit = (tr: Transaction) => {
      const release = start.holdPreview()
      owner.dispatch(
        tr
          .setMeta(COMMIT_GEOMETRY, true)
          .setMeta(HOLD_GEOMETRY_PAINT, { release })
          .setMeta('uiEvent', 'drop'),
      )
      if (owner.read().state.doc === doc) release()
    }
    canvas.addEventListener(
      'dragover',
      (event) => {
        event.preventDefault()
        const drop = destinationAt(event)
        if (drop) start.showPreview(drop.left, drop.top)
        else start.hidePreview()
        if (event.dataTransfer) event.dataTransfer.dropEffect = drop ? 'move' : 'none'
      },
      events,
    )
    canvas.addEventListener(
      'drop',
      (event) => {
        event.preventDefault()
        event.stopPropagation()
        stop()
        const { state } = owner.read()
        if (state.doc !== doc || !owner.editor.isEditable) return
        const drop = destinationAt(event)
        if (!drop) return
        start.showPreview(drop.left, drop.top)
        if (drop.offsets) {
          submit(
            state.tr
              .setNodeAttribute(from, 'tblFloatSource', 'left')
              .setNodeAttribute(from, 'tblFloatSuppressed', true)
              .setNodeAttribute(from, 'tblFloatEdited', true)
              .setNodeAttribute(from, 'tblFloatHorzAnchor', 'page')
              .setNodeAttribute(from, 'tblFloatVertAnchor', 'text')
              .setNodeAttribute(from, 'tblFloatXSpec', null)
              .setNodeAttribute(from, 'tblFloatYSpec', null)
              .setNodeAttribute(from, 'tblFloatXTwips', drop.offsets.x)
              .setNodeAttribute(from, 'tblFloatYTwips', drop.offsets.y)
              .setNodeAttribute(from, 'tblFloatDistance', {
                left: drop.offsets.sideClearance,
                right: drop.offsets.sideClearance,
                // A fragmented table must still be able to split at its rows.
                top: fragmented ? 0 : drop.offsets.y,
              }),
          )
          return
        }
        // Both positions belong to the authoritative document, even when the
        // browser started and ended the drag in different editable pages.
        const tr = state.tr.delete(selection.from, selection.to)
        const position = tr.mapping.map(drop.destination)
        tr.replaceRangeWith(position, position, table)
        if (!tr.doc.nodeAt(position)?.eq(table)) return
        submit(tr.setSelection(NodeSelection.create(tr.doc, position)))
        const confirmed = owner.read()
        navigate({
          reason: 'selection',
          revision: confirmed.revision,
          selection: confirmed.state.selection,
          focus: true,
        })
      },
      events,
    )
    return stop
  }

  function paperAtClientY(top: number, requested?: number): FloatingPicturePaper | undefined {
    const current = result
    if (!current || current.layout.document !== owner.read().state.doc) return
    const rect = canvas.getBoundingClientRect()
    const scale = canvasScale()
    if (scale <= 0) return
    const offset = (top - rect.top) / scale
    const index = requested ?? current.pages.findIndex((page) => offset < page.top + page.height)
    const page = current.pages[index]
    const cut = page && current.layout.cuts[page.cutIndex]
    if (!page || !cut || cut.blank) return
    const margins = pageMargins(page.section, cut.pageNo, options.mirrorMargins)
    const left = rect.left + page.left * scale
    const right = left + page.width * scale
    const paperTop = rect.top + page.top * scale
    const paperBottom = paperTop + page.height * scale
    return {
      index,
      left,
      right,
      paperTop,
      paperBottom,
      marginLeft: left + (margins.left / 15) * scale,
      marginRight: right - (margins.right / 15) * scale,
      marginTop: paperTop + (page.section.marginTop / 15) * scale,
      bodyTop: paperTop + effectiveTopPx(page.section, cut.hf.headerPx) * scale,
      bodyBottom: paperBottom - effectiveBottomPx(page.section, cut.hf.footerPx) * scale,
    }
  }

  function pictureAnchorsOnPaper(index: number): ImageParagraphAnchor[] {
    const surface = mounts.get(index)?.surface
    const view = surface?.view
    const anchors: ImageParagraphAnchor[] = []
    if (!surface || !view) return anchors
    view.state.doc.forEach((node, local) => {
      if (!node.isTextblock) return
      const pos = surface.toSource(local)
      const dom = view.nodeDOM(local)
      if (pos !== undefined && dom instanceof HTMLElement) {
        const next = view.nodeDOM(local + node.nodeSize)
        const afterTop = next instanceof HTMLElement ? next.getBoundingClientRect().top : undefined
        anchors.push({ pos, node, dom, rect: dom.getBoundingClientRect(), afterTop })
      }
    })
    return anchors
  }

  function createMount(index: number, inert = false, preview?: HTMLElement): PageMount {
    const root = host.ownerDocument.createElement('div')
    root.dataset.docPage = String(index + 1)
    root.inert = inert
    root.style.cssText = 'position:absolute;box-shadow:var(--docs-page-shadow)'
    const paper = host.ownerDocument.createElement('div')
    paper.style.cssText = 'position:absolute;inset:0;background:var(--page-bg,var(--docs-paper))'
    const body = host.ownerDocument.createElement('div')
    body.style.cssText = 'position:absolute;inset:0'
    const stories = host.ownerDocument.createElement('div')
    stories.style.cssText = 'position:absolute;inset:0;pointer-events:none;overflow:clip'
    paper.append(body, stories)
    root.append(paper)
    const parent = preview ?? canvas
    parent.append(root)
    if (preview) {
      const surface = createViewportSurface(body, {
        readSource: () => owner.read(),
        dispatch: () => {},
        requestRange: () => {},
        editable: () => false,
        nodeViews,
        attributes: bodyAttributes,
      })
      return { root, paper, body, stories, surface, publication: -1 }
    }
    const editor = owner.editor
    const props = editor.options.editorProps ?? {}
    const surface: ViewportSurface = createViewportSurface(body, {
      ownerEditor: editor,
      selectionBand: () => {
        const page = result?.pages[index]
        const cut = page && result?.layout.cuts[page.cutIndex]
        if (!page || !cut || root.inert) return null
        const sheet = root.getBoundingClientRect()
        const scale = sheet.width / page.width
        const margins = pageMargins(page.section, cut.pageNo, options.mirrorMargins)
        return {
          left: sheet.left,
          textLeft: sheet.left + (margins.left / 15) * scale,
          textRight: sheet.right - (margins.right / 15) * scale,
          top: sheet.top + effectiveTopPx(page.section, cut.hf.headerPx) * scale,
          bottom: sheet.bottom - effectiveBottomPx(page.section, cut.hf.footerPx) * scale,
        }
      },
      tableHandles: { container: canvas, startMove: startTableMove },
      objectDrag: {
        dispatch: (transaction) => owner.dispatch(transaction),
        paperAt: paperAtClientY,
        anchorsOnPaper: pictureAnchorsOnPaper,
      },
      readSource: () => owner.read(),
      dispatch: (tr) => {
        const previous = dispatching
        dispatching = index
        try {
          return owner.dispatch(tr)
        } finally {
          dispatching = previous
        }
      },
      editable: () => editor.options.editable !== false,
      requestRange: navigate,
      documentBoundary: (edge, extend) => {
        const layout = completedOutputLayout(result, owner.read().state.doc)
        const position =
          layout && (layout.keyboardBoundaries?.[edge] ?? result?.localBoundary?.(edge))
        if (position != null) return position
        if (!options.onUnavailable) return undefined
        // The incoming editor is mounted hidden while the outgoing paper
        // stays visible. Resolve the native key after that handoff.
        options.onUnavailable(index, 'document-keyboard-boundary', {
          keyboardBoundary: { edge, extend },
        })
        return 'handled'
      },
      nodeViews,
      decorations: projectEditorDecorations,
      attributes: bodyAttributes,
      clipboard: {
        clipboardTextParser: props.clipboardTextParser,
        handlePaste: props.handlePaste,
        transformPasted: props.transformPasted,
        transformPastedHTML: props.transformPastedHTML,
        beforePaste: props.handleDOMEvents?.paste,
      },
      isCurrent: (packet) =>
        !disposed && packet.revision === revision && packet.publication === publication,
      onPublished: () => {
        paintAnnotations?.(root, index, surface, marginDrafts)
        paintPaperLineNumbers(paper, surface.view?.dom, result?.lineNumbers?.[index] ?? [])
      },
    })
    if (!inert && (active === undefined || active === index)) {
      active = index
      surface.activate()
    }
    root.addEventListener('focusin', () => {
      active = index
      schedule()
    })
    return { root, paper, body, stories, surface, publication: -1 }
  }
  // The owner has a mapped DOM/focus target before the first page arrives.
  mounts.set(0, createMount(0))

  function viewportWindow(current: Publication) {
    const rect = canvas.getBoundingClientRect()
    const scale = canvasScale()
    const visible = new Set<number>()
    if (scale <= 0) return { scale, visible }
    const pane = scroller.getBoundingClientRect()
    const top = (pane.top - rect.top) / scale
    const bottom = (pane.bottom - rect.top) / scale
    current.pages.forEach((page, i) => {
      if (page.top + page.height >= top - 24 && page.top <= bottom + 24) visible.add(i)
    })
    if (visible.size === 0 && current.pages.length)
      visible.add(top < 0 ? 0 : current.pages.length - 1)
    return { scale, visible }
  }

  /** Retain the preceding paper and prepare the following two in idle time.
   * They share the normal page surface and are retired with the publication. */
  function neighboringPages(current: Publication, visible: ReadonlySet<number>) {
    const first = Math.min(...visible)
    const last = Math.max(...visible)
    return [last + 1, last + 2, first - 1].filter(
      (index) => index >= 0 && index < current.pages.length,
    )
  }

  function demandCurrentLayout(extent: Publication, doc: EditorState['doc']) {
    // A published extent remains useful for locating the scroll request
    // after its reader stops. Do not materialize stale page contents from it.
    // Pages already mounted reconcile the transaction immediately. Only an
    // unresolved navigation or an unmounted requested page needs the solver.
    if (!completeLayout || foregroundOutputs) return
    const explicit = navigation?.document === doc || endDemand?.doc === doc
    const mounted = (index: number) => (mounts.get(index)?.publication ?? -1) >= 0
    if (!explicit && [...viewportWindow(extent).visible].every(mounted)) return
    win.clearTimeout(editTimer)
    void completeLayout()
  }

  function publishBody(
    mount: PageMount,
    page: ModelViewportPage,
    index: number,
    body: ModelViewportBody,
    staged = false,
  ) {
    mount.body.hidden = false
    if (mount.repeat) mount.repeat.layer.hidden = false
    const { clip } = body
    const state = remote ? owner.read().state : undefined
    const shown = mount.shown
    // A completed layout can confirm the exact packet already painted for this revision.
    const confirmed =
      shown?.staged &&
      shown.state === state &&
      shown.revision === revision &&
      sameLayoutValue(shown.body, body)
    const content = confirmed ? shown.content : { ...body.content, clip }
    clipPage(mount.body, page, clip)
    const status = mount.surface.publish({ revision, publication, sequence: ++sequence, content })
    if (status === 'needs-range')
      throw new Error(`Page ${index + 1} cannot map its content to the document`)
    mount.shown =
      state && status === 'applied'
        ? { revision, publication, state, body, content, staged }
        : undefined
    if (status === 'applied') mount.clip = clip
    else mount.clip = undefined
    if (confirmed && status === 'applied' && !mount.repeat?.surface) return
    if (body.repeatedHeader) {
      if (!mount.repeat) {
        const layer = host.ownerDocument.createElement('div')
        layer.style.cssText = 'position:absolute;inset:0;pointer-events:none'
        layer.inert = true
        layer.setAttribute('aria-hidden', 'true')
        mount.paper.append(layer)
        mount.repeat = { layer }
      }
      const repeat = mount.repeat
      const { content } = body.repeatedHeader
      clipPage(repeat.layer, page, body.repeatedHeader.clip)
      const first = content.blocks[0]
      const view = mount.surface.view?.dom
      const table = body.repeatedHeader.copyFromBody && mount.surface.nodeDOM(first.from)
      const paper =
        status === 'applied' && view && table && table.nodeType === 1
          ? copyViewportTableHeader(
              view,
              table as Element,
              content.canvas,
              first.box,
              body.repeatedHeader.geometry,
            )
          : undefined
      repeat.copy?.replica.destroy()
      if (paper) {
        repeat.surface?.destroy()
        repeat.surface = undefined
        repeat.copy = {
          from: first.from,
          canvas: content.canvas,
          box: first.box,
          replica: paper,
        }
        repeat.layer.replaceChildren(paper.element)
      } else {
        if (!repeat.surface) {
          repeat.layer.replaceChildren()
          repeat.surface = createViewportSurface(repeat.layer, {
            readSource: () => owner.read(),
            dispatch: () => {},
            requestRange: () => {},
            editable: () => false,
            nodeViews,
            attributes: { class: 'tiptap doc-page' },
          })
        }
        repeat.copy = undefined
        const painted = repeat.surface.publish({
          revision,
          publication,
          sequence: ++sequence,
          content,
        })
        if (painted !== 'applied')
          throw new Error(`Page ${index + 1} could not display its repeated table header`)
      }
    } else if (mount.repeat) {
      mount.repeat.surface?.destroy()
      mount.repeat.copy?.replica.destroy()
      mount.repeat.layer.remove()
      delete mount.repeat
    }
  }

  function paintStories(mount: PageMount, current: Publication, page: ModelViewportPage) {
    const stories = options.paintPaper?.(
      page,
      current.layout.cuts[page.cutIndex],
      current.pages.length,
      current.sectionCounts[page.cutIndex],
    )
    if (stories) publishModelPageStories(mount.stories, stories)
  }

  function scrollPageY(y: number, align?: ScrollLogicalPosition) {
    const rect = canvas.getBoundingClientRect()
    const scale = canvasScale()
    const screenY = rect.top + y * scale
    const pane = scroller.getBoundingClientRect()
    if (align === 'start') scroller.scrollTop += screenY - pane.top - 8
    else if (align === 'center' || screenY < pane.top + 12 || screenY >= pane.bottom - 12)
      scroller.scrollTop += screenY - (pane.top + pane.bottom) / 2
  }

  const overviews = new WeakMap<Publication, DocumentPageOverview>()
  function pageOverview(): DocumentPageOverview | null {
    const current = result
    const snapshot = owner.read()
    if (!current || isPhasedContentPending() || !completedOutputLayout(current, snapshot.state.doc))
      return null
    const cached = overviews.get(current)
    if (cached) return cached
    const { pages, layout } = current
    const valid = () =>
      !disposed &&
      current === result &&
      !current.signal.aborted &&
      owner.read().state.doc === layout.document
    // Only a block split across sheets needs caret geometry to classify a hit.
    let pageByPosition: Map<number, number | null> | undefined
    function buildPageIndex() {
      const indexByPosition = new Map<number, number | null>()
      for (const [index, page] of pages.entries()) {
        const cut = layout.cuts[page.cutIndex]
        if (cut.blank || cut.lead.kind === 'tail') continue
        const next = layout.cuts[page.cutIndex + 1]?.lead
        const end =
          !next || next.kind === 'tail'
            ? layout.blocks.length
            : next.block + (next.kind === 'block' ? 0 : 1)
        for (let i = cut.lead.block; i < end; i++) {
          const pos = layout.blocks[i]?.sourcePos
          if (pos !== undefined) indexByPosition.set(pos, indexByPosition.has(pos) ? null : index)
        }
      }
      return indexByPosition
    }
    const overview: DocumentPageOverview = {
      pages,
      async preview(index, target, signal) {
        const page = pages[index]
        if (!valid() || !page || signal.aborted) return
        const blank = layout.cuts[page.cutIndex].blank
        const body = blank ? undefined : await current.readPage(index)
        if (!valid() || signal.aborted) return
        const mount = createMount(index, true, target)
        try {
          const zoomStyle = host.closest<HTMLElement>('.doc-zoom')?.style
          if (zoomStyle) {
            for (const name of zoomStyle)
              if (name.startsWith('--'))
                mount.root.style.setProperty(name, zoomStyle.getPropertyValue(name))
          }
          Object.assign(mount.root.style, {
            inset: '0',
            width: `${page.width}px`,
            height: `${page.height}px`,
            boxShadow: 'none',
          })
          if (body && !('unavailable' in body)) publishBody(mount, page, index, body)
          paintStories(mount, current, page)
        } catch (error) {
          removePage(mount)
          throw error
        }
        return () => removePage(mount)
      },
      async containing(positions, signal) {
        const indexByPosition = (pageByPosition ??= buildPageIndex())
        const found = new Set<number>()
        for (const pos of positions) {
          if (!valid() || signal.aborted) break
          if (pos < 0 || pos >= layout.document.content.size) continue
          const resolved = layout.document.resolve(pos)
          const known = indexByPosition.get(resolved.posAtIndex(resolved.index(0), 0))
          const index = known ?? (await current.locate(pos))?.index
          if (index !== undefined) found.add(index)
        }
        return found
      },
      reveal(index, focus) {
        if (!valid() || !pages[index]) return
        const { state } = owner.read()
        navigation = {
          document: state.doc,
          position: state.selection.head,
          page: index,
          focus,
          selection: state.selection,
        }
        navigationSequence++
        schedule()
      },
    }
    overviews.set(current, overview)
    return overview
  }

  async function paint(preparation?: { layout: Publication; index: number }) {
    if (painting || disposed || canvasParked() || !result) return
    painting = true
    let attempted: Publication | undefined
    try {
      do {
        pending = false
        const current: Publication | undefined = result
        if (!current || (preparation && preparation.layout !== current)) break
        const document = owner.read().state.doc
        if (current.signal.aborted || current.layout.document !== document) {
          demandCurrentLayout(current, document)
          break
        }
        attempted = current
        const request = preparation ? undefined : navigation
        if (request && owner.read().state.doc !== request.document) navigation = undefined
        let focusPage: number | undefined
        let lineY: number | undefined
        let fallbackReveal: EditorState['selection'] | undefined
        const serial = navigationSequence
        if (request && navigation === request && request.document === current.layout.document) {
          const page = request.page === undefined ? undefined : current.pages[request.page]
          const target =
            page && request.page !== undefined
              ? { index: request.page, y: page.top }
              : await current.locate(request.position, active)
          if (
            disposed ||
            canvasParked() ||
            current !== result ||
            current.signal.aborted ||
            serial !== navigationSequence
          )
            continue
          if (target || !current.partial) navigation = undefined
          if (target) {
            if (request.revealOnFallback) fallbackReveal = request.selection
            lineY = target.y
            if (
              request.focus &&
              (request.page !== undefined || canvas.contains(host.ownerDocument.activeElement))
            )
              focusPage = target.index
            scrollPageY(target.y, request.page === undefined ? request.scrollAlign : 'start')
            active = target.index
            mounts.get(active)?.surface.activate()
          }
        }
        const { scale, visible } = viewportWindow(current)
        if (scale <= 0) break
        if (!preparation) visiblePages = [...visible]
        const demand = preparation ? [preparation.index] : visible
        const pagePublication = publication
        // Geometry edits replace the old page bodies and their clips together.
        // Collect the new packets before updating any visible page.
        const pageBodies =
          current.atomicGrid || geometryPaint
            ? new Map<number, Awaited<ReturnType<Publication['readPage']>>>()
            : undefined
        if (pageBodies) {
          for (const i of demand) {
            if (
              mounts.get(i)?.publication !== pagePublication &&
              !current.layout.cuts[current.pages[i].cutIndex].blank
            )
              pageBodies.set(i, await current.readPage(i))
            if (disposed || canvasParked() || current !== result || current.signal.aborted) break
          }
          if (disposed || canvasParked() || current !== result || current.signal.aborted) continue
        }
        const adjacent = neighboringPages(current, visible)
        const resident = new Set([...visible, ...adjacent])
        for (const [i, mount] of mounts) {
          // Wheel scrolling preserves the caret and pending keyboard input, even
          // when the paragraph is outside the viewport. Only one root owns focus.
          const ownsInput =
            mount.surface.view?.composing || mount.root.contains(host.ownerDocument.activeElement)
          if (resident.has(i) || ownsInput) {
            mount.root.inert = !visible.has(i) && !ownsInput
            continue
          }
          const margin = mount.root.querySelector<HTMLElement>(':scope > .page-margin-annotations')
          if (margin) readMarginDrafts(margin, marginDrafts, false)
          removePage(mount)
          mounts.delete(i)
          if (active === i) active = undefined
        }
        for (const i of demand) {
          const page = current.pages[i]
          const mount = mounts.get(i) ?? createMount(i, !visible.has(i))
          mounts.set(i, mount)
          mount.root.inert = !visible.has(i)
          if (active === undefined && !preparation) {
            active = i
            mount.surface.activate()
          }
          if (mount.publication === publication) {
            if (!mount.root.inert) {
              mount.surface.refreshPresentation()
              mount.repeat?.surface?.refreshPresentation()
            }
            continue
          }
          Object.assign(mount.root.style, {
            top: `${page.top}px`,
            left: `${page.left}px`,
            width: `${page.width}px`,
            height: `${page.height}px`,
          })
          if (current.layout.cuts[page.cutIndex].blank) {
            paintStories(mount, current, page)
            mount.body.hidden = true
            if (mount.repeat) mount.repeat.layer.hidden = true
            mount.publication = publication
            continue
          }
          const body = pageBodies?.get(i) ?? (await current.readPage(i))
          if (
            disposed ||
            canvasParked() ||
            current !== result ||
            pagePublication !== publication ||
            current.signal.aborted ||
            (preparation && pending)
          )
            break
          if ('unavailable' in body) {
            if (preparation) {
              let failed = failedPreparation.get(current)
              if (!failed) failedPreparation.set(current, (failed = new Set()))
              failed.add(i)
              removePage(mount)
              mounts.delete(i)
              continue
            }
            if (options.onUnavailable) {
              finishGeometryPaint()
              options.onUnavailable(
                i,
                body.unavailable,
                serial !== navigationSequence
                  ? undefined
                  : request?.page !== undefined
                    ? { page: request.page }
                    : fallbackReveal
                      ? { selection: fallbackReveal }
                      : undefined,
              )
              return
            }
            mount.body.hidden = true
            if (mount.repeat) mount.repeat.layer.hidden = true
            mount.publication = publication
            options.onError(new Error(`Page ${i + 1}: ${body.unavailable}`))
            continue
          }
          publishBody(mount, page, i, body)
          // Header/footer insertion can start its own font loads. It belongs
          // to this page's paint, not to the font barrier for measuring its body.
          if (i === 0) performance.mark('open-v2:page:content')
          paintStories(mount, current, page)
          mount.publication = publication
        }
        if (
          geometryPaint &&
          !preparation &&
          !current.partial &&
          current === result &&
          !current.signal.aborted &&
          [...visible].every((i) => mounts.get(i)?.publication === publication)
        ) {
          const selection = owner.read().state.selection
          if (geometryPaint.revealPicture && selection instanceof NodeSelection) {
            const pane = scroller.getBoundingClientRect()
            for (const i of visible) {
              const image = renderedImageBounds(mounts.get(i)?.surface.nodeDOM(selection.from))
              if (!image || (image.bottom > pane.top && image.top < pane.bottom)) continue
              if (image.top >= pane.bottom) scroller.scrollTop += image.top - pane.bottom + 32
              else scroller.scrollTop += image.bottom - pane.top - 32
              break
            }
          }
          finishGeometryPaint()
        }
        if (
          !preparation &&
          pictureAnchor?.document === current.layout.document &&
          !current.partial
        ) {
          for (const index of demand) {
            const image = renderedImageBounds(
              mounts.get(index)?.surface.nodeDOM(pictureAnchor.position),
            )
            if (!image) continue
            scroller.scrollTop +=
              image.top - scroller.getBoundingClientRect().top - pictureAnchor.screenOffset
            pictureAnchor = undefined
            break
          }
        }
        if (
          focusPage !== undefined &&
          !disposed &&
          result === current &&
          !navigation &&
          active === focusPage &&
          serial === navigationSequence &&
          (request?.page !== undefined ||
            host.ownerDocument.activeElement === host.ownerDocument.body ||
            canvas.contains(host.ownerDocument.activeElement))
        ) {
          const destination = mounts.get(focusPage)?.surface
          if (request?.page !== undefined && destination?.view) {
            const clip = destination.clipBounds()
            const bounds = destination.view.dom.getBoundingClientRect()
            // The first body line can be a continuation of an earlier paragraph or table.
            const hit = clip && destination.hitTest({ left: bounds.left + 1, top: clip.top + 1 })
            const cut = current.layout.cuts[current.pages[focusPage].cutIndex]
            const lead =
              cut.lead.kind === 'tail'
                ? undefined
                : current.layout.blocks[cut.lead.block]?.sourcePos
            const pos = cut.lead.kind === 'block' ? lead : (hit?.pos ?? lead)
            if (pos !== undefined) {
              const { state } = owner.read()
              owner.dispatch(state.tr.setSelection(TextSelection.near(state.doc.resolve(pos), 1)))
            }
          }
          destination?.view?.focus()
          if (
            request?.caretX !== undefined &&
            lineY !== undefined &&
            request.selection.eq(owner.read().state.selection)
          ) {
            const point = {
              left: request.caretX,
              top: canvas.getBoundingClientRect().top + lineY * scale,
            }
            const position = destination?.hitTest(point)?.pos
            if (position !== undefined && position !== request.position) {
              const { state } = owner.read()
              const head = state.doc.resolve(position)
              if (head.sameParent(state.selection.$head))
                owner.dispatch(
                  state.tr.setSelection(
                    TextSelection.between(request.extend ? state.selection.$anchor : head, head),
                  ),
                )
            }
          }
        }
      } while (pending && !preparation)
    } catch (error) {
      if (preparation) {
        let failed = failedPreparation.get(preparation.layout)
        if (!failed) failedPreparation.set(preparation.layout, (failed = new Set()))
        failed.add(preparation.index)
      } else if (!disposed && !(error instanceof DOMException && error.name === 'AbortError')) {
        finishGeometryPaint()
        options.onError(error)
      }
    } finally {
      painting = false
      if (attempted?.onPresented) {
        const done = attempted.onPresented
        attempted.onPresented = undefined
        done()
      }
      if (pending) {
        if (result?.onPresented) void paint()
        else schedule()
      } else prepareAdjacentPage()
    }
  }

  function prepareAdjacentPage() {
    const current = result
    if (
      !current ||
      canvasParked() ||
      current.partial ||
      current.signal.aborted ||
      navigation ||
      foregroundOutputs ||
      idlePreparation !== undefined ||
      disposed ||
      !win.requestIdleCallback
    )
      return
    const remaining = () => {
      const { visible } = viewportWindow(current)
      if (!visible.size) return
      return neighboringPages(current, visible).find(
        (index) =>
          mounts.get(index)?.publication !== publication &&
          !failedPreparation.get(current)?.has(index),
      )
    }
    if (remaining() === undefined) return
    idlePreparation = win.requestIdleCallback(() => {
      idlePreparation = undefined
      if (disposed || current !== result || current.signal.aborted || pending || painting) return
      const index = remaining()
      if (index !== undefined) void paint({ layout: current, index })
    })
  }

  function schedule() {
    pending = true
    if (!scheduled)
      scheduled = win.requestAnimationFrame(() => {
        scheduled = 0
        void paint()
      })
  }
  let lastSelection = owner.read().state.selection
  let pictureAnchor: ViewportAnchor | undefined
  function capturePictureAnchor(
    snapshot: ReturnType<typeof owner.read>,
    accepted: readonly Transaction[],
  ) {
    if (!accepted.some((tr) => tr.docChanged)) return false
    const previous = accepted[0].before
    const selection = snapshot.state.selection
    if (!(selection instanceof NodeSelection) || !(lastSelection instanceof NodeSelection))
      return false
    const before = previous.nodeAt(lastSelection.from)
    const after = selection.node
    const inline = after.type.name === 'docInlineImage'
    const wrap = inline ? 'wrap' : 'imageWrap'
    if (!before) return false
    const converted = before.type !== after.type
    if (!converted && before.attrs[wrap] === after.attrs[wrap]) return false
    // A drag can also change the wrapping mode. Explicit placement supersedes
    // viewport preservation, so the released object stays under the pointer.
    const coordinates = inline
      ? ['offsetXEmu', 'offsetYEmu', 'relH', 'relV']
      : ['imageOffsetXEmu', 'imageOffsetYEmu', 'imageRelH', 'imageRelV', 'imagePosH', 'imagePosV']
    if (
      !converted &&
      coordinates.some(
        (attr) => after.attrs[attr] != null && after.attrs[attr] !== before.attrs[attr],
      )
    )
      return false
    let range = { from: lastSelection.from, to: lastSelection.to, type: before.type.name }
    for (const tr of accepted) {
      const mapped = mapPictureRange(tr, range, range.type, true)
      if (!mapped) return false
      range = mapped
    }
    if (range.from !== selection.from || range.type !== after.type.name) return false
    const pane = scroller.getBoundingClientRect()
    for (const mount of mounts.values()) {
      if (mount.root.inert) continue
      // The accepted state is already authoritative. Read the still-painted packet
      // via its previous source mapping to capture the same object on screen.
      const image = renderedImageBounds(mount.surface.previousNodeDOM(lastSelection.from, previous))
      if (!image || image.bottom <= pane.top || image.top >= pane.bottom) continue
      pictureAnchor = {
        position: range.from,
        screenOffset: image.top - pane.top,
        document: snapshot.state.doc,
      }
      return true
    }
    return false
  }
  function reconcileSurfaces(
    snapshot: ReturnType<typeof owner.read>,
    accepted?: readonly Transaction[],
    retainPaint = false,
  ) {
    const previousSelection = lastSelection
    const selection = (lastSelection = snapshot.state.selection)
    if (accepted?.length)
      for (const [index, mount] of mounts) {
        // Prepared neighbors cannot accept input. Their next publication
        // installs the current source when the page becomes visible.
        if (mount.root.inert) continue
        mount.surface.reconcile(accepted, retainPaint || index === dispatching)
        mount.repeat?.surface?.reconcile(accepted, retainPaint)
        if (retainPaint) continue
        const repeat = mount.repeat
        const copy = repeat?.copy
        if (!repeat || !copy) continue
        const oldFrom = copy.from
        const oldTable = accepted[0].before.nodeAt(oldFrom)
        for (const tr of accepted) copy.from = tr.mapping.map(copy.from, 1)
        const table = snapshot.state.doc.nodeAt(copy.from)
        const selectionChanged =
          !previousSelection.eq(selection) &&
          ((!previousSelection.empty &&
            oldTable &&
            previousSelection.to > oldFrom &&
            previousSelection.from < oldFrom + oldTable.nodeSize) ||
            (!selection.empty &&
              table &&
              selection.to > copy.from &&
              selection.from < copy.from + table.nodeSize))
        if ((!selectionChanged && oldTable === table) || copy.refreshPending) continue
        copy.refreshPending = true
        // The dispatching view applies the owner's accepted edit after the
        // subscription returns. Read its final DOM, once, before the frame.
        queueMicrotask(() => {
          copy.refreshPending = false
          if (disposed || mounts.get(index) !== mount || mount.repeat?.copy !== copy) return
          const view = mount.surface.view?.dom
          const tableDOM = mount.surface.nodeDOM(copy.from)
          if (!view || tableDOM?.nodeType !== 1) return
          const table = tableDOM as Element
          if (copy.replica.update(view, table)) return
          const paper = copyViewportTableHeader(view, table, copy.canvas, copy.box)
          if (!paper) return
          copy.replica.destroy()
          copy.replica = paper
          repeat.layer.replaceChildren(paper.element)
        })
      }
  }

  function publishGridPaint(
    previous: Publication,
    prepared: NonNullable<WireLayout['preparedPages']>,
  ) {
    if (disposed || painting || foregroundOutputs || canvasParked() || result !== previous) return
    const { visible } = viewportWindow(previous)
    if (visible.size !== prepared.length) return
    const pages = prepared.map(({ index, body }) => ({
      body,
      index,
      mount: mounts.get(index),
      page: previous.pages[index],
    }))
    if (
      pages.some(
        ({ index, mount }) =>
          !visible.has(index) ||
          !mount ||
          mount.publication !== publication ||
          mount.root.inert ||
          mount.surface.view?.composing,
      )
    )
      return
    for (const { body, index, mount, page } of pages) publishBody(mount!, page, index, body, true)
  }

  function rememberGridPaint(grid?: TableGridEdit) {
    const source = result
    if (
      !grid ||
      !source ||
      !completedOutputLayout(source, grid.previous) ||
      source.fontEpoch !== fontEpoch ||
      fonts.status !== 'loaded'
    )
      return
    const pages: NonNullable<typeof previousGridPaint>['pages'] = []
    for (const index of viewportWindow(source).visible) {
      const shown = mounts.get(index)?.shown
      if (!shown || shown.publication !== publication || shown.revision !== revision) return
      pages.push({ index, page: source.pages[index], body: shown.body })
    }
    return { document: source.layout.document, settings: source.settings, fontEpoch, pages }
  }

  function refresh(accepted?: readonly Transaction[]) {
    const snapshot = owner.read()
    const needsPaper = accepted?.some(needsGeometryPublication)
    const commit =
      needsPaper ||
      accepted?.some((tr) => tr.getMeta(COMMIT_GEOMETRY) || changesOnlyTableGeometry(tr))
    const isolatedCommit = remote && commit
    const grid = accepted && commit ? tableGridEdit(accepted) : undefined
    const previous = result
    const restored = grid && revision !== snapshot.revision ? previousGridPaint : undefined
    if (revision !== snapshot.revision)
      previousGridPaint = isolatedCommit ? rememberGridPaint(grid) : undefined
    // Send the accepted model to the isolated renderer before reconciling the
    // local DOM so the two renderers can work on the same revision concurrently.
    if (isolatedCommit) refreshLayout(snapshot, commit, grid)
    if (pictureAnchor && accepted?.length)
      pictureAnchor = mapViewportAnchor(pictureAnchor, accepted, snapshot.state)
    const drop = accepted?.map((tr) => tr.getMeta(HOLD_GEOMETRY_PAINT)).find(Boolean) as
      GeometryPaintHold | undefined
    if (drop) {
      finishGeometryPaint()
      pictureAnchor = undefined
      geometryPaint = drop
    } else if (needsPaper && !geometryPaint) {
      geometryPaint = { release() {} }
    }
    // An atomic publication and a screen anchor are independent. Only an
    // explicit drop replaces the screen anchor with the gesture's placement.
    const keepPicturePaint = !drop && accepted && capturePictureAnchor(snapshot, accepted)
    const keepGeometryPaint = !!geometryPaint || keepPicturePaint
    reconcileSurfaces(snapshot, accepted, keepGeometryPaint)
    if (!isolatedCommit) refreshLayout(snapshot, commit || keepGeometryPaint, grid)
    else if (
      grid &&
      previous &&
      restored &&
      fonts.status === 'loaded' &&
      restored.fontEpoch === fontEpoch &&
      restored.settings === options.settings() &&
      restored.document.eq(snapshot.state.doc) &&
      restored.pages.every(({ index, page }) => sameLayoutValue(previous.pages[index], page))
    )
      publishGridPaint(previous, restored.pages)
  }

  function refreshLayout(
    snapshot: ReturnType<typeof owner.read>,
    commit?: boolean,
    grid?: TableGridEdit,
  ) {
    if (disposed || (revision === snapshot.revision && controller)) return
    if (revision >= 0) remote?.cancel(revision)
    revision = snapshot.revision
    const run = ++generation
    controller?.abort()
    if (foregroundOutputs !== 0 || canvasParked()) {
      win.clearTimeout(editTimer)
      controller = undefined
      completeLayout = undefined
      return
    }
    const nextController = new AbortController()
    controller = nextController
    const { signal } = nextController
    const calculate = async () => {
      const settings = options.settings()
      const reader = foreground
        ? options.source(snapshot.state, foreground.host, signal)
        : undefined
      const readCache: ModelViewportReadCache = {}
      if (reader) signal.addEventListener('abort', () => reader.window.destroy(), { once: true })
      const publish = (
        layout: Layout,
        partial: boolean,
        remotePublication?: number,
        prepared?: PreparedModelWindow,
        preparedPages?: WireLayout['preparedPages'],
      ) => {
        signal.throwIfAborted()
        if (disposed || run !== generation) return
        const samePaper =
          !partial &&
          result &&
          !result.partial &&
          result.settings === settings &&
          result.layout.cuts === layout.cuts
            ? result
            : undefined
        const pages = samePaper?.pages ?? modelViewportPages(layout, settings, options.fallback)
        if (partial) pages.pop()
        if (!pages.length || (partial && result && pages.length < result.pages.length)) return
        const last = pages[pages.length - 1]
        const measuredFonts = fontEpoch
        const preparedBodies =
          preparedPages?.length && new Map(preparedPages.map(({ index, body }) => [index, body]))
        publication++
        // The local reader owns one measurement window shared by visible paint,
        // thumbnails and caret measurement. Avoid borrowing it concurrently.
        let reading = Promise.resolve()
        function read<T>(operation: () => Promise<T>): Promise<T> {
          if (remote) return operation()
          const task = reading.then(operation)
          reading = task.then(
            () => {},
            () => {},
          )
          return task
        }
        const published: Publication = {
          partial,
          atomicGrid: !!grid,
          fontEpoch: measuredFonts,
          layout,
          pages,
          lineNumbers: modelViewportLineNumbers(layout, pages, settings, options.mirrorMargins),
          signal,
          sectionCounts: samePaper?.sectionCounts ?? sectionPageCounts(layout.slices),
          settings,
          readPage: (index) =>
            read(async () => {
              const preparedBody = preparedBodies && preparedBodies.get(index)
              if (preparedBody) return preparedBody
              if (remote && remotePublication !== undefined)
                return remote.page(snapshot.revision, remotePublication, index)
              if (prepared && !prepared.mounted.view.isDestroyed) {
                const body = await readPreparedModelViewportPage(
                  reader!,
                  layout,
                  pages[index],
                  options.mirrorMargins,
                  prepared,
                )
                if (!('unavailable' in body)) return body
              }
              return readModelViewportPage(
                reader!,
                layout,
                pages[index],
                options.mirrorMargins,
                readCache,
                fontEpoch === measuredFonts && fonts.status === 'loaded',
              )
            }),
          locate: (position, active) =>
            read(() =>
              remote && remotePublication !== undefined
                ? remote.locate(snapshot.revision, remotePublication, position, active)
                : locateModelViewportTarget(reader!, layout, pages, position, active),
            ),
        }
        const preserveEnd = !partial && endDemand?.doc === snapshot.state.doc && atScrollEnd()
        result = published
        if (!samePaper) {
          canvas.style.width = `${Math.max(...pages.map((p) => p.left + p.width))}px`
          canvas.style.height = `${last.top + last.height}px`
        }
        if (preserveEnd && endDemand) {
          scroller.scrollTop = scroller.scrollHeight
          endDemand.top = scroller.scrollTop
        }
        options.onPages?.(pages)
        if (!partial) options.onLayout(layout, pages)
        if (grid || preserveEnd || navigation?.document === snapshot.state.doc) {
          // The requested page already has geometry. Begin reading it before
          // the next animation frame, while ordinary paints remain coalesced.
          pending = true
          void paint()
        } else schedule()
        return published
      }
      const paintFirstPage = async (published: Publication) => {
        await afterInitialViewportPaint(win, signal, (mounted) => {
          published.onPresented = mounted
          // Start the visible presentation even in a host that throttles
          // animation callbacks. The frame gate handles yielding afterwards.
          void paint()
        })
        initialPresented = true
      }
      if (remote && options.isolated) {
        let openingPaint: Promise<void> | undefined
        const data = options.isolated.source(snapshot.state, grid)
        await remote.paginate(
          data,
          settings,
          snapshot.revision,
          !result || result.partial,
          signal,
          ({ preparedPages, ...geometry }, partial, id) => {
            const published = publish(
              { ...geometry, document: snapshot.state.doc },
              partial,
              id,
              undefined,
              preparedPages,
            )
            if (settings.openingOnly && published && !initialPresented && !openingPaint) {
              openingPaint = paintFirstPage(published)
              void openingPaint.catch(() => {}) // The remote solve may still be accepting source.
            }
          },
          grid,
          result && visiblePages,
          (prepared) => {
            if (signal.aborted || !result || !grid) return
            publishGridPaint(result, prepared)
          },
        )
        await openingPaint
        return
      }
      const source = options.source(snapshot.state, measure!.host, signal)
      const publishPrefix = async (layout: Layout, prepared?: PreparedModelWindow) => {
        const published = publish(layout, true, undefined, prepared)
        if (published && !initialPresented) await paintFirstPage(published)
      }
      try {
        const width = scroller.clientWidth
        const height = scroller.clientHeight
        const dpr = win.devicePixelRatio
        const measurementEpoch = () =>
          fonts.status === 'loaded' &&
          win.devicePixelRatio === dpr &&
          scroller.clientWidth === width &&
          scroller.clientHeight === height
            ? fontEpoch
            : undefined
        if (
          !measurementCache ||
          measurementCache.settings !== settings ||
          measurementCache.dpr !== dpr ||
          measurementCache.width !== width ||
          measurementCache.height !== height
        )
          measurementCache = {
            settings,
            dpr,
            width,
            height,
            records: new MeasurementRecords(measurementEpoch),
          }
        source.records = measurementCache.records
        source.tableTracks = true
        const compatibleEnvironment =
          previousLocal &&
          previousLocal.layout.document === seed?.document &&
          previousLocal.settings === settings &&
          previousLocal.fontEpoch === fontEpoch &&
          fonts.status === 'loaded' &&
          previousLocal.dpr === win.devicePixelRatio &&
          previousLocal.width === width &&
          previousLocal.height === height
        const previous =
          compatibleEnvironment &&
          previousLocal &&
          sameLocalFlowInputs(previousLocal.inputs, source)
            ? seed
            : undefined
        // Only the solver may decide whether the local edit preserved geometry.
        const completed = previous?.independentTableFills ? previousLocal?.layout : undefined
        const complete = await paginateModelDocument(
          source,
          settings,
          {
            previous,
            completed,
            gridEdit: grid && grid.previous === previous?.document ? grid : undefined,
            remember: (next) => {
              if (!signal.aborted && run === generation) seed = next
            },
          },
          !result || result.partial ? publishPrefix : undefined,
          { opening: !initialPresented, retainPaint: true },
        )
        publish(complete, false)
        if (grid) markGridPublication(complete.slices.length, complete.out)
        if (result && result.layout === complete) {
          const { doc, plans, metaOf, hasVertical, marginTopPx } = source
          previousLocal = {
            layout: complete,
            inputs: { doc, plans, metaOf, hasVertical, marginTopPx },
            settings,
            fontEpoch,
            dpr: win.devicePixelRatio,
            width,
            height,
          }
          result.localBoundary = (edge) =>
            (edge === 'end' && complete.cuts.at(-1)?.lead.kind === 'tail') ||
            (edge === 'start' && complete.cuts[0]?.blank)
              ? null
              : readHostedTextBoundary(source, edge)
        }
      } finally {
        source.window.destroy()
      }
    }
    win.clearTimeout(editTimer)
    let calculation: Promise<void> | undefined
    const start = () =>
      (calculation ??= calculate().catch((error) => {
        if (!signal.aborted && !disposed) {
          finishGeometryPaint()
          options.onError(error)
        }
      }))
    completeLayout = start
    if (commit && remote) void start()
    else if (commit) {
      queueMicrotask(() => {
        if (!signal.aborted) void start()
      })
    } else if (result) {
      // The visible editor has already accepted ordinary input. Coalesce its
      // revisions before measuring hidden flow so rapid edits can keep painting.
      editTimer = win.setTimeout(start, 80)
    } else void start()
  }
  function reconfigure(next: ModelViewportOptions, force = false) {
    const previousContext = options.layoutContext
    const nextContext = next.layoutContext
    if (
      !force &&
      !remote &&
      !next.isolated &&
      next.mirrorMargins === options.mirrorMargins &&
      next.fallback === options.fallback &&
      previousContext &&
      nextContext &&
      previousContext.length === nextContext.length &&
      previousContext.every((value, i) => Object.is(value, nextContext[i])) &&
      sameModelPageSettings(options.settings(), next.settings())
    ) {
      // Values not used by this paper (e.g. the single-section fallback)
      // may have changed during a React commit. Keep this generation and
      // hand the new consumer the frames it can already use.
      options = { ...next, settings: options.settings }
      if (result) options.onPages?.(result.pages)
      return false
    }
    // A style or section change invalidates layout, while the live editing
    // surfaces still own the native caret, IME and keyboard focus.
    controller?.abort()
    const reusedRuntime =
      !force && next.isolated && remote?.configureBeforeReady(presentation(next, next.isolated))
    if (!reusedRuntime) {
      remote?.destroy()
      remote = connect(next)
    }
    measure?.root.remove()
    foreground?.root.remove()
    options = next
    measure = remote ? undefined : measurementHost(host, scroller)
    foreground = remote ? undefined : measurementHost(host, scroller)
    seed = undefined
    previousLocal = undefined
    measurementCache = undefined
    controller = undefined
    revision = -1
    refresh()
    return true
  }
  let resolution = win.matchMedia(`(resolution: ${win.devicePixelRatio}dppx)`)
  const onScaleChanged = () => {
    resolution.removeEventListener('change', onScaleChanged)
    resolution = win.matchMedia(`(resolution: ${win.devicePixelRatio}dppx)`)
    resolution.addEventListener('change', onScaleChanged)
    reconfigure(options, true)
  }
  resolution.addEventListener('change', onScaleChanged)
  // The scaled paper's outer slot reserves the scroll extent separately from
  // the unscaled canvas. Follow that extent while an end request is held.
  let extent = host
  while (extent.parentElement && extent.parentElement !== scroller) extent = extent.parentElement
  const resize = new ResizeObserver(() => {
    keepScrollEnd()
    schedule()
  })
  resize.observe(scroller)
  resize.observe(extent)
  function onScroll() {
    const doc = owner.read().state.doc
    const top = scroller.scrollTop
    if (result && !result.partial) {
      if (result.layout.document !== doc && atScrollEnd()) endDemand = { doc, top }
      else if (endDemand?.doc !== doc || Math.abs(top - endDemand.top) > 2) endDemand = undefined
    }
    if (result && (result.signal.aborted || result.layout.document !== doc))
      demandCurrentLayout(result, doc)
    schedule()
  }
  scroller.addEventListener('scroll', onScroll, { passive: true })
  function pauseIncompleteLayout() {
    if (completedOutputLayout(result, owner.read().state.doc)) return
    win.clearTimeout(editTimer)
    remote?.cancel(revision)
    controller?.abort()
    controller = undefined
    completeLayout = undefined
    generation++
  }
  app?.addEventListener(PRINT_CANVAS_PARKED, pauseIncompleteLayout, { signal: lifetime.signal })
  app?.addEventListener(
    PRINT_CANVAS_RESUMED,
    () => {
      refresh()
      schedule()
    },
    { signal: lifetime.signal },
  )
  refresh()
  return {
    refresh,
    reconfigure,
    finishOpeningLayout() {
      if (options.settings().openingOnly) return completeLayout?.()
    },
    pageOverview,
    retainPaintForHandoff() {
      handingOffPaint = true
      controller?.abort()
      if (revision >= 0) remote?.cancel(revision)
      win.clearTimeout(editTimer)
      const minHeight = host.style.minHeight
      host.style.minHeight = `${host.offsetHeight}px`
      host.dataset.nativePaintPending = ''
      canvas.dataset.retainedPaper = ''
      canvas.inert = true
      canvas.setAttribute('aria-hidden', 'true')
      Object.assign(canvas.style, {
        position: 'absolute',
        top: '0',
        left: '50%',
        translate: '-50% 0',
        zIndex: '1',
      })
      return () => {
        delete host.dataset.nativePaintPending
        host.style.minHeight = minHeight
      }
    },
    handoffAnchor() {
      const { state } = owner.read()
      if (pictureAnchor?.document === state.doc && pictureAnchor.position === state.selection.from)
        return pictureAnchor
    },
    inputView() {
      return active === undefined ? undefined : mounts.get(active)?.surface.view
    },
    setSpellcheck(enabled: boolean) {
      bodyAttributes.spellcheck = enabled ? 'true' : 'false'
      for (const { surface } of mounts.values())
        surface.view?.setProps({ attributes: surface.view.props.attributes })
    },
    setMarginPainter(painter: PaintAnnotations | undefined) {
      paintAnnotations = painter
      for (const [index, mount] of mounts) {
        if (!painter) clearMarginAnnotations(mount.root)
        else if (!mount.body.hidden && mount.publication >= 0)
          painter(mount.root, index, mount.surface, marginDrafts)
      }
    },
    async runForegroundOutput<T>(operation: () => Promise<T>): Promise<T> {
      if (disposed || remote) return operation()
      if (foregroundOutputs++ === 0) {
        outputIdle = new Promise((resolve) => {
          finishOutput = resolve
        })
        pauseIncompleteLayout()
      }
      try {
        return await operation()
      } finally {
        if (--foregroundOutputs === 0) {
          finishOutput?.()
          outputIdle = undefined
          finishOutput = undefined
          refresh()
        }
      }
    },
    async documentForSave(state: EditorState) {
      const doc = state.doc
      if (!doc.content.content.some((node) => node.attrs.fieldDisplay?.kind === 'tocLine'))
        return doc
      let current: typeof completeLayout
      do {
        if (outputIdle) await outputIdle
        if (disposed || owner.read().state.doc !== doc || !completeLayout) return doc
        current = completeLayout
        win.clearTimeout(editTimer)
        await current()
      } while (current !== completeLayout)
      const layout = completedOutputLayout(result, doc)
      if (!layout?.cuts.length) return doc
      const { headings, displays } = measuredHeadingPages(
        doc,
        layout,
        owner.editor.storage.listNumbering?.styles,
      )
      const tr = state.tr
      const pageOfBookmark = tocBookmarkPages(options.tocSource ?? [], layout)
      return applyTocPageDisplays(doc, tr, headings, displays, pageOfBookmark) ? tr.doc : doc
    },
    async captureOutputBody(
      caller: AbortSignal,
      state = owner.read().state,
      dirty = false,
      purpose: 'html' | 'paged' = 'html',
      settleHtml?: (
        view: EditorView,
        refresh: NonNullable<CapturedOutputBody['refreshToc']>,
        blockPlans: CapturedOutputBody['blockPlans'],
      ) => void,
    ) {
      const signal = AbortSignal.any([caller, lifetime.signal])
      let needsToc = false
      state.doc.forEach((node) => {
        const field = node.attrs.fieldDisplay
        if (field?.kind === 'tocLine' && (dirty || (field.anchor && !field.right?.trim())))
          needsToc = true
      })
      const cached = purpose === 'html' ? completedOutputLayout(printedPaper, state.doc) : undefined
      const toc = needsToc && options.tocSource ? { source: options.tocSource, dirty } : undefined
      const generation = controller?.signal
      const fills =
        cached?.fills ??
        (purpose === 'html' && !toc
          ? completedOutputLayout(result, state.doc)?.rowFills
          : new Map())
      const body = await captureModelOutputBody(
        { ...options, editor: owner.editor },
        state,
        signal,
        fills,
        toc,
      )
      const refresh = body.refreshToc
      if (!refresh) return body
      try {
        if (cached && !refresh(cached.geometry)) return body
        body.refreshToc = (geometry, rowFills) => {
          if (refresh(geometry)) return true
          if (generation && !generation.aborted && owner.read().state.doc === state.doc) {
            // Keep only coordinates: a BlockBox retains the entire output DOM.
            printedPaper = {
              partial: false,
              signal: generation,
              layout: {
                document: state.doc,
                geometry: {
                  blocks: geometry.blocks.map(({ top, docxIndex, sourcePos }) => ({
                    top,
                    docxIndex,
                    sourcePos,
                  })),
                  cuts: geometry.cuts.map(({ start, display }) => ({ start, display })),
                },
                fills: rowFills,
              },
            }
          }
          return false
        }
        if (purpose === 'html') {
          if (!settleHtml) throw new Error('Document paper geometry is unavailable')
          settleHtml(body.view, body.refreshToc, body.blockPlans)
        }
        return body
      } catch (error) {
        body.destroy()
        throw error
      }
    },
    destroy() {
      finishGeometryPaint()
      disposed = true
      lifetime.abort()
      stopImageReader()
      controller?.abort()
      resolution.removeEventListener('change', onScaleChanged)
      resize.disconnect()
      scroller.removeEventListener('scroll', onScroll)
      win.cancelAnimationFrame(scheduled)
      if (idlePreparation !== undefined) win.cancelIdleCallback(idlePreparation)
      win.clearTimeout(editTimer)
      for (const mount of mounts.values()) removePage(mount)
      mounts.clear()
      remote?.destroy()
      measure?.root.remove()
      foreground?.root.remove()
      canvas.remove()
    },
  }
}
