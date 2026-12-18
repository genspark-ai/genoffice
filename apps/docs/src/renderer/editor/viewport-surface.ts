import {
  extensions as coreExtensions,
  getTextBetween,
  getTextSerializersFromSchema,
  type Editor,
} from '@tiptap/core'
import { redoNoScroll, undoNoScroll } from '@tiptap/pm/history'
import { keydownHandler } from '@tiptap/pm/keymap'
import {
  AllSelection,
  EditorState,
  NodeSelection,
  Selection,
  TextSelection,
  type Command,
  type Transaction,
} from '@tiptap/pm/state'
import { Mapping, StepMap } from '@tiptap/pm/transform'
import {
  CellSelection,
  columnResizingPluginKey,
  deleteCellSelection,
  handlePaste as pasteIntoTable,
  tableEditingKey,
} from '@tiptap/pm/tables'
import { Decoration, DecorationSet, EditorView, type EditorProps } from '@tiptap/pm/view'
import { sourceCompositionKey } from './source-composition'
import { bufferStreamingText } from './streaming-tail-guard'
import { isPhasedContentPending } from '../phased-content'
import { aiQueueAnchorsKey } from './ai-queue-anchors'
import { fitFormattingMarks, formattingMarksPluginKey } from './formatting-marks'
import {
  inlinePictureResizePlugin,
  protectedBoxPlugins,
  tableGridBorderPx,
  type FloatingObjectDragDocument,
} from './extensions'
import { inlinePictureCaretPlugin } from './inline-picture-caret'
import { tableBorderHover, tableColumnResize } from './table-border-hover'
import { tableColumnDrag } from './table-column-drag'
import { type TableMoveStart, tableHandlePlugin } from './table-handle'
import { tableRowDrag } from './table-row-drag'
import { authoredPageBreakMove } from './page-gap-nav'
import {
  arrowAcrossWindow,
  arrowDirection,
  caretOnLine,
  extendViewportArrow,
  logicalDirection,
} from './viewport-arrow'
import { mountDocumentPresentation, type DocumentPresentation } from './document-presentation'
import { installSelectionBar, type SelectionBand } from './selection-bar'
import { multiSelectKey } from './multi-select'
import { projectViewportDecorations } from './viewport-decorations'
import {
  clippedTextSelection,
  createViewportEditing,
  isViewportTableGeometryEdit,
  needsGeometryPublication,
  projectViewportFollowUps,
  projectViewportTransaction,
  viewportPlacementMapping,
  type EditingViewport,
} from './viewport-editing'
import type { LayoutBox } from './viewport-fragments'
import type { ViewportContent } from './viewport-layout'
import { measuredTableGrid } from './table-sizing'

export interface ViewportPacket {
  revision: number
  publication: number
  sequence: number
  content: ViewportContent
}

interface SourceState {
  state: EditorState
  revision: number
}

export interface ViewportRangeRequest {
  /** A selection request must reveal the owner's selection in the measured range. */
  reason: 'layout' | 'geometry' | 'selection' | 'transaction' | 'source' | 'navigation'
  revision: number
  selection: Selection
  /** A keyboard move must continue accepting input at its destination. */
  focus?: boolean
  /** Repeat an explicit reveal in native coordinates if this page cannot be painted. */
  revealOnFallback?: boolean
  scrollAlign?: ScrollLogicalPosition
  /** Client x to retain on the destination line after a vertical arrow. */
  caretX?: number
  extend?: boolean
  /** A UI navigation target can differ from the owner's selection. */
  target?: { from: number; to: number; align: 'node' | 'caret' }
  transaction?: Transaction
}

export interface ViewportSurfaceOptions {
  ownerEditor?: Editor
  readSource(): SourceState
  editable?(source: EditorState): boolean
  /** Dispatch synchronously. Return the applied chain when the owner appends steps. */
  dispatch(transaction: Transaction): readonly Transaction[] | void
  requestRange(request: ViewportRangeRequest): void
  documentBoundary?(edge: 'start' | 'end', extend: boolean): number | 'handled' | undefined
  /** A newer request may supersede a frame that was deferred during composition. */
  isCurrent?(packet: ViewportPacket): boolean
  onPublished?(packet: ViewportPacket): void
  attributes?: Record<string, string>
  clipboard?: Pick<
    EditorProps,
    'clipboardTextParser' | 'handlePaste' | 'transformPasted' | 'transformPastedHTML'
  > & { beforePaste?: NonNullable<EditorProps['handleDOMEvents']>['paste'] }
  selectionBand?(): SelectionBand | null
  nodeViews?: EditorProps['nodeViews']
  tableHandles?: {
    container: HTMLElement
    startMove(position: number, start: TableMoveStart): (() => void) | undefined
  }
  objectDrag?: Pick<FloatingObjectDragDocument, 'dispatch' | 'paperAt' | 'anchorsOnPaper'>
  /** Decorations use viewport-local positions. */
  decorations?: (source: EditorState, editing: EditingViewport) => readonly Decoration[]
}

export interface ViewportSurface {
  activate(): void
  hitTest(point: { left: number; top: number }): { pos: number; inside: number } | null
  pageEdge(end: boolean): number | undefined
  reconcile(transactions: readonly Transaction[], retainPaint?: boolean): void
  refreshPresentation(): void
  previousNodeDOM(position: number, document: EditorState['doc']): Node | null
  nodeDOM(position: number): globalThis.Node | null
  toLocal(position: number): number | undefined
  toSource(position: number): number | undefined
  clipBounds(): { top: number; bottom: number } | undefined
  readonly view: EditorView | undefined
  publish(packet: ViewportPacket): 'applied' | 'deferred' | 'stale' | 'needs-range'
  /** Retire this publication and any prior answers for the revision. */
  invalidate(publication: number, revision?: number): void
  destroy(): void
}

function positionedBox(box: LayoutBox, left: number, top: number, intrinsic = false): string {
  return [
    'position:absolute',
    `left:${box.left - left}px`,
    `top:${box.top - top}px`,
    `width:${box.width}px`,
    `height:${intrinsic ? 'auto' : `${box.height}px`}`,
    'right:auto',
    'bottom:auto',
    'margin:0',
    'min-width:0',
    'min-height:0',
    'max-width:none',
    'max-height:none',
    'box-sizing:border-box',
    'transform:none',
  ]
    .map((value) => `${value} !important`)
    .join(';')
}

type BorderOffsets = Map<number, { left: number; top: number }>

function placementDecorations(
  content: ViewportContent,
  editing: EditingViewport,
  borders?: BorderOffsets,
): DecorationSet {
  const decorations = projectViewportDecorations(content.decorations ?? [], editing, content.blocks)
  editing.doc.forEach((node, position, index) => {
    const block = content.blocks[index]
    const topShift = block.topShift ?? 0
    const continuation =
      (block.paragraph && block.paragraph.from > block.from + 1) ||
      (block.tableCellText && block.tableCellText.from > block.tableCellText.position + 1)
    decorations.push(
      Decoration.node(
        position,
        position + node.nodeSize,
        {
          style:
            (block.tableCellTypography ? `${block.tableCellTypography};` : '') +
            positionedBox(
              block.box,
              content.canvas.left,
              content.canvas.top - topShift,
              !!block.tableRows,
            ) +
            (continuation ? ';text-indent:0 !important' : '') +
            (block.hidden ? ';visibility:hidden !important;pointer-events:none !important' : ''),
        },
        node.type.spec.tableRole === 'table'
          ? { viewportBlock: true, measuredTableGrid: measuredTableGrid(node) }
          : { viewportBlock: true },
      ),
    )
    for (const picture of block.pictures ?? []) {
      const from = editing.toLocal(picture.from)!
      const to = editing.toLocal(picture.to)!
      const border = borders?.get(position)
      decorations.push(
        Decoration.node(
          from,
          to,
          {
            style: positionedBox(
              picture.box,
              block.box.left + (border?.left ?? 0),
              block.box.top + topShift + (border?.top ?? 0),
            ),
          },
          { viewportPicture: true },
        ),
      )
    }
  })
  return DecorationSet.create(editing.doc, decorations)
}

function retainsPlacements(
  previous: EditingViewport,
  next: EditingViewport,
  content: ViewportContent,
  geometry: DecorationSet,
): boolean {
  if (previous.doc.childCount !== next.doc.childCount) return false
  const blocks = new Set<number>()
  const pictures = new Set<number>()
  for (const decoration of geometry.find()) {
    if (decoration.spec.viewportBlock) blocks.add(decoration.from)
    if (decoration.spec.viewportPicture) pictures.add(decoration.from)
  }
  let complete = true
  next.doc.forEach((node, position, index) => {
    if (!blocks.has(position) || previous.doc.child(index).type !== node.type) complete = false
    if (content.blocks[index].pictures) {
      node.forEach((_child, offset) => {
        if (!pictures.has(position + 1 + offset)) complete = false
      })
    }
  })
  return complete
}

// Descendants positioned absolutely start from a paragraph's padding edge.
function pictureBorders(view: EditorView, content: ViewportContent): BorderOffsets {
  const borders: BorderOffsets = new Map()
  view.state.doc.forEach((_node, position, index) => {
    if (!content.blocks[index].pictures?.length) return
    const element = view.nodeDOM(position)
    if (!element || element.nodeType !== 1) return
    const style = view.dom.ownerDocument.defaultView!.getComputedStyle(element as Element)
    const left = Number.parseFloat(style.borderLeftWidth) || 0
    const top = Number.parseFloat(style.borderTopWidth) || 0
    if (left || top) borders.set(position, { left, top })
  })
  return borders
}

function positionTocLeaders(view: EditorView, content: ViewportContent): void {
  view.state.doc.forEach((_node, position, index) => {
    const root = view.nodeDOM(position)
    if (!(root instanceof HTMLElement)) return
    const widths = content.blocks[index].tocLeaders
    const tails = root.querySelectorAll<HTMLElement>('.doc-toc-tail')
    tails.forEach((tail, i) => {
      const width = widths?.length === tails.length ? widths[i] : null
      if (typeof width === 'number' && Number.isFinite(width) && width >= 0)
        tail.style.setProperty('--doc-toc-gap', `${width}px`)
      else tail.style.removeProperty('--doc-toc-gap')
    })
  })
}

function localSelection(selection: Selection, editing: EditingViewport): Selection | undefined {
  if (selection instanceof AllSelection) return new AllSelection(editing.doc)
  if (selection instanceof NodeSelection) {
    const table = editing.projectedTables?.find(({ source }) => source === selection.from)
    if (table) return NodeSelection.create(editing.doc, table.local)
  }
  const anchor = editing.toLocal(selection.anchor)
  const head = editing.toLocal(selection.head)
  if (anchor === undefined || head === undefined) return clippedTextSelection(selection, editing)
  if (
    selection.ranges.some(
      ({ $from, $to }) =>
        editing.toLocal($from.pos) === undefined || editing.toLocal($to.pos) === undefined,
    )
  )
    return
  const result = selection.map(
    editing.doc,
    new Mapping([StepMap.offset(anchor - selection.anchor)]),
  )
  if (
    result.anchor === anchor &&
    result.head === head &&
    result.constructor === selection.constructor
  )
    return result
}

function confirmedEditing(
  previous: EditingViewport,
  transaction: Transaction,
  source: EditorState['doc'],
): EditingViewport {
  // The mapper already checked the resulting slice. Its left edge and
  // synthetic boundary tokens are unchanged; accepted edits move the right edge.
  const delta = transaction.doc.content.size - previous.doc.content.size
  const sourceRange = { from: previous.sourceRange.from, to: previous.sourceRange.to + delta }
  const localRange = { from: previous.localRange.from, to: previous.localRange.to + delta }
  const offset = sourceRange.from - localRange.from
  return {
    cellTextblock: previous.cellTextblock,
    projectedTables: previous.projectedTables?.map(({ source, local }) => {
      const next = transaction.mapping.map(local)
      return { source: source + next - local, local: next }
    }),
    source,
    doc: transaction.doc,
    sourceRange,
    localRange,
    toSource: (position) =>
      Number.isInteger(position) && position >= localRange.from && position <= localRange.to
        ? position + offset
        : undefined,
    toLocal: (position) =>
      Number.isInteger(position) && position >= sourceRange.from && position <= sourceRange.to
        ? position - offset
        : undefined,
  }
}

function validBox(box: LayoutBox): boolean {
  return (
    [box.left, box.top, box.width, box.height].every(Number.isFinite) &&
    box.width >= 0 &&
    box.height >= 0
  )
}

function readWindow(source: EditorState, content: ViewportContent): EditingViewport | undefined {
  if (
    !validBox(content.canvas) ||
    content.blocks.some(
      ({ box, pictures }) => !validBox(box) || pictures?.some((picture) => !validBox(picture.box)),
    )
  )
    return
  const editing = createViewportEditing(source.doc, content.blocks)
  if (!editing || !content.model) return editing
  try {
    if (
      content.model.from === editing.sourceRange.from &&
      content.model.to === editing.sourceRange.to &&
      editing.doc.eq(source.schema.nodeFromJSON(content.model.document))
    )
      return editing
  } catch {
    // A packet for a different schema cannot enter the view.
  }
}

/** Content picked from the same placement index shares immutable boxes and
 * fragments. Scrolling within this window moves the canvas without updating PM. */
function samePlacements(previous: ViewportContent, next: ViewportContent): boolean {
  return (
    previous.canvas === next.canvas &&
    previous.clip === next.clip &&
    previous.decorations?.length === next.decorations?.length &&
    (previous.decorations?.every((decoration, index) => decoration === next.decorations?.[index]) ??
      true) &&
    previous.blocks.length === next.blocks.length &&
    previous.blocks.every((block, index) => {
      const other = next.blocks[index]
      if (block === other) return true
      return (
        block.from === other.from &&
        block.to === other.to &&
        (block.box === other.box ||
          (block.paragraph &&
            block.box.top === other.box.top &&
            block.box.left === other.box.left &&
            block.box.width === other.box.width &&
            block.box.height === other.box.height)) &&
        block.paragraph?.from === other.paragraph?.from &&
        block.paragraph?.to === other.paragraph?.to &&
        block.tableRows?.from === other.tableRows?.from &&
        block.tableRows?.to === other.tableRows?.to &&
        block.tableCellText?.position === other.tableCellText?.position &&
        block.tableCellText?.from === other.tableCellText?.from &&
        block.tableCellText?.to === other.tableCellText?.to &&
        block.tableCellTypography === other.tableCellTypography &&
        block.topShift === other.topShift &&
        block.hidden === other.hidden &&
        block.tocLeaders === other.tocLeaders &&
        block.pictures?.length === other.pictures?.length &&
        (block.pictures?.every((picture, i) => picture === other.pictures?.[i]) ?? true)
      )
    })
  )
}

// ProseMirror's ViewTreeUpdater looks ahead five siblings for an exact match.
const VIEW_REUSE_LOOKAHEAD = 5

const selectedCellPositions = new WeakMap<CellSelection, Set<number>>()

function cellPositions(selection: CellSelection) {
  const existing = selectedCellPositions.get(selection)
  if (existing) return existing
  const positions = new Set<number>()
  selection.forEachCell((_cell, position) => positions.add(position))
  selectedCellPositions.set(selection, positions)
  return positions
}

export function createViewportSurface(
  mount: HTMLElement,
  options: ViewportSurfaceOptions,
): ViewportSurface {
  const window = mount.ownerDocument.defaultView!
  const root = mount.ownerDocument.createElement('div')
  root.style.cssText = 'position:relative;isolation:isolate;margin-inline:auto'
  mount.append(root)
  let view: EditorView | undefined
  let stopSelectionBar: (() => void) | undefined
  let disposed = false
  let endingComposition = false
  let compositionSession: symbol | undefined
  let compositionTimer: number | undefined
  const pendingHistory: Command[] = []
  let newest: ViewportPacket | undefined
  let deferred: ViewportPacket | undefined
  let invalidated: Pick<ViewportPacket, 'revision' | 'publication'> | undefined
  let current:
    | {
        content: ViewportContent
        editing: EditingViewport
        geometry: DecorationSet
        parked: boolean
        naturalFlow?: boolean
        naturalOffset?: number
        source: EditorState
        pendingSource?: { document: EditorState['doc']; mapping: Mapping }
        stamp: Pick<ViewportPacket, 'revision' | 'publication'>
      }
    | undefined

  function projectedTable(position: number) {
    const source = activeMap()?.projectedTables?.find(({ local }) => local === position)?.source
    return current?.content.blocks.find(({ from }) => from === source)
  }

  function fragmentedTableSelection(selection: Selection, local: Selection): boolean {
    const tables = current?.editing.projectedTables
    if (selection instanceof CellSelection && !(local instanceof CellSelection)) {
      const position = selection.$anchorCell.start(-1) - 1
      return tables?.some(({ source }) => source === position) ?? false
    }
    return (
      selection instanceof NodeSelection &&
      (tables?.some(({ source }) => source === selection.from) ?? false)
    )
  }

  const { nodes } = options.readSource().state.schema
  const resizePlugins = [
    ...(Object.values(nodes).some((type) => type.spec.tableRole === 'table')
      ? [
          tableBorderHover(),
          tableColumnDrag(tableGridBorderPx),
          tableRowDrag(),
          tableColumnResize(),
        ]
      : []),
    ...(nodes.docInlineImage
      ? [inlinePictureResizePlugin(), inlinePictureCaretPlugin(() => current?.parked === false)]
      : []),
    ...(nodes.docProtected
      ? protectedBoxPlugins({
          ...options.objectDrag,
          readState: () => options.readSource().state,
          dispatch: options.objectDrag?.dispatch ?? options.dispatch,
          toSource: (position) => activeMap()?.toSource(position),
        })
      : []),
  ]
  const tableHandles = options.tableHandles
  if (tableHandles && nodes.docTable) {
    resizePlugins.push(
      tableHandlePlugin({
        container: tableHandles.container,
        visibleCorners(table, position) {
          if (!view || !current || retired(current.stamp)) return { move: false, resize: false }
          const bounds = clipBounds()
          if (!bounds) return { move: true, resize: true }
          const { top, bottom } = bounds
          const block = projectedTable(position)
          const resize = !block?.tableRows || block.tableRows.to === block.to - 1
          return {
            move: table.bottom > top && table.top < bottom,
            moveTop: Math.max(table.top, top),
            resize: resize && table.bottom > top && table.bottom <= bottom + 1,
          }
        },
        resizeSource(position) {
          const block = projectedTable(position)
          if (!block?.tableCorner) return
          return {
            ...block.tableCorner,
            position: block.from,
            read: () => options.readSource().state,
            dispatch: (tr) => options.dispatch(tr),
          }
        },
        startMove(position, start) {
          const editing = activeMap()
          const from =
            editing?.projectedTables?.find(({ local }) => local === position)?.source ??
            editing?.toSource(position)
          return from === undefined ? undefined : tableHandles.startMove(from, start)
        },
      }),
    )
  }

  const request = (
    reason: ViewportRangeRequest['reason'],
    source: SourceState,
    transaction?: Transaction,
  ) =>
    options.requestRange({
      reason,
      revision: source.revision,
      selection: source.state.selection,
      transaction,
    })

  const retired = (packet: Pick<ViewportPacket, 'revision' | 'publication'>) =>
    invalidated?.revision === packet.revision && packet.publication <= invalidated.publication

  const editable = () => options.editable?.(options.readSource().state) ?? true

  const ownerFocusEvent = (type: 'focus' | 'blur') => (_view: EditorView, event: FocusEvent) => {
    // A key repeat may have needed an off-page paragraph before its actual
    // sheet was mounted. Restore this sheet as focus leaves the temporary view.
    if (
      type === 'blur' &&
      !disposed &&
      current?.naturalFlow &&
      newest &&
      newest.revision === options.readSource().revision &&
      !retired(newest)
    )
      paint(newest)
    const owner = options.ownerEditor
    if (!owner) return false
    const focus = coreExtensions.focusEventsPluginKey.get(owner.state)
    return focus?.props.handleDOMEvents?.[type]?.call(focus, owner.view, event) ?? false
  }

  const canvasAttributes = (content: ViewportContent, extra?: string) => {
    const { width, height } = content.canvas
    return {
      ...options.attributes,
      'data-paper-local-editor': 'true',
      style: [
        options.attributes?.style,
        'position:relative !important',
        'box-sizing:border-box !important',
        'margin:0 !important',
        'padding:0 !important',
        'border-width:0 !important',
        `width:${width}px !important`,
        `height:${height}px !important`,
        `min-height:${height}px !important`,
        extra,
      ]
        .filter(Boolean)
        .join(';'),
    }
  }

  const attributes = () => {
    const { content, parked, naturalFlow, naturalOffset } = current!
    const box = content.blocks.find((b) => !b.hidden)?.box
    const padding =
      naturalFlow && box
        ? `padding:${Math.max(0, box.top - content.canvas.top)}px ${Math.max(0, content.canvas.left + content.canvas.width - box.left - box.width)}px 0 ${Math.max(0, box.left - content.canvas.left)}px !important`
        : ''
    return canvasAttributes(
      content,
      [
        parked ? 'caret-color:transparent !important' : '',
        padding,
        naturalOffset ? `translate:0 ${naturalOffset}px !important` : '',
      ]
        .filter(Boolean)
        .join(';'),
    )
  }

  const decorations = (state: EditorState) => {
    const { editing, geometry, source } = current!
    const formatted = [...(options.decorations?.(source, editing) ?? [])]
    if (state.selection instanceof CellSelection)
      state.selection.forEachCell((cell, pos) => {
        formatted.push(Decoration.node(pos, pos + cell.nodeSize, { class: 'selectedCell' }))
      })
    else if (source.selection instanceof CellSelection && editing.projectedTables?.length) {
      const selected = cellPositions(source.selection)
      state.doc.descendants((node, local) => {
        const role = node.type.spec.tableRole
        if (role !== 'cell' && role !== 'header_cell') return
        const position = editing.toSource(local)
        if (position !== undefined && selected.has(position))
          formatted.push(Decoration.node(local, local + node.nodeSize, { class: 'selectedCell' }))
      })
    }
    const clipped = clippedTextSelection(source.selection, editing)
    if (clipped && !clipped.empty) {
      formatted.push(
        Decoration.inline(clipped.from, clipped.to, { class: 'viewport-text-selection' }),
      )
    }
    return formatted.length ? geometry.add(state.doc, formatted) : geometry
  }

  const showConfirmed = (
    mounted: NonNullable<typeof current>,
    confirmed: SourceState,
    visible: Transaction,
  ): boolean => {
    if (current !== mounted || !view) return false
    const editing = confirmedEditing(mounted.editing, visible, confirmed.state.doc)
    let geometry = mounted.geometry.map(viewportPlacementMapping(visible), editing.doc)
    let naturalFlow = mounted.naturalFlow
    let anchor: { y: number; min: number; max: number; scale: number } | undefined
    if (
      visible.docChanged &&
      !naturalFlow &&
      !retainsPlacements(mounted.editing, editing, mounted.content, geometry)
    ) {
      // Object operations wait for their next placement instead of rendering
      // the edited object and its neighbors in the provisional text flow.
      if (!(confirmed.state.selection instanceof TextSelection)) return false
      // A split/merge has already committed. Keep native input on the new
      // bounded document in ordinary flow until its page geometry arrives.
      if (mounted.content.blocks.some((b) => b.pictures || b.paragraph || b.tableCellText))
        return false
      const { clip, canvas } = mounted.content
      if (clip && !mounted.parked && view.hasFocus() && !view.composing) {
        const root = view.dom.getBoundingClientRect()
        const scale = canvas.width ? root.width / canvas.width : 0
        if (scale > 0) {
          const y = view.coordsAtPos(view.state.selection.head).top
          const min = root.top + (clip.top - canvas.top) * scale
          const max = min + clip.height * scale
          if (y >= min && y < max) anchor = { y, min, max, scale }
        }
      }
      geometry = geometry.remove(
        geometry.find().filter((d) => d.spec.viewportBlock || d.spec.viewportPicture),
      )
      naturalFlow = true
    }
    const selection = localSelection(confirmed.state.selection, editing)
    current = {
      ...mounted,
      editing,
      geometry,
      parked: !selection,
      naturalFlow,
      source: confirmed.state,
      pendingSource: undefined,
    }
    const storedMarks = selection && !view.composing ? confirmed.state.storedMarks : null
    if (
      (!visible.docChanged && view.state.doc === editing.doc) ||
      (visible.scrolledIntoView && selection && visible.before === view.state.doc)
    ) {
      // Keep pointer gestures and the visible view's scroll-to-caret counter
      // when the exact local transaction can be applied to its current state.
      const tr = visible.docChanged ? visible : view.state.tr
      const next = selection ?? Selection.atStart(editing.doc)
      if (!tr.selection.eq(next)) tr.setSelection(next)
      tr.setStoredMarks(storedMarks)
      if (visible.scrolledIntoView && selection) tr.scrollIntoView()
      view.updateState(view.state.apply(tr))
    } else {
      view.updateState(
        EditorState.create({ doc: editing.doc, selection, plugins: resizePlugins, storedMarks }),
      )
    }
    if (anchor && selection) {
      const caret = view.coordsAtPos(view.state.selection.head)
      if (caret.top < anchor.min || caret.bottom > anchor.max) {
        // The old page still defines the edit clip while a split/join is being
        // paginated. Keep the provisional natural-flow caret inside that clip.
        current.naturalOffset = (anchor.y - caret.top) / anchor.scale
        view.setProps({})
      }
    }
    const formatting = formattingMarksPluginKey.getState(confirmed.state)
    if (formatting?.meta.on && formatting !== formattingMarksPluginKey.getState(mounted.source))
      fitFormattingMarks(view.dom)
    return true
  }

  // A whole-selection edit can join blocks outside this page. Keep the existing
  // input host on the actual caret paragraph until pagination places it again.
  const continueAtCaret = (
    source: SourceState,
    caretX?: number,
    extend?: boolean,
    reveal?: Pick<ViewportRangeRequest, 'scrollAlign' | 'revealOnFallback'>,
  ) => {
    const mounted = current
    if (!mounted || !view) return
    const { state } = source
    const { $head } = state.selection
    const visible = mounted.content.blocks.filter((block) => !block.hidden)
    const box = (visible.find((block) => block.to >= $head.pos) ?? visible.at(-1))?.box
    if ($head.depth && $head.parent.isTextblock && box) {
      const block = { from: $head.before(1), to: $head.after(1), box }
      const editing = createViewportEditing(state.doc, [
        $head.depth === 1
          ? block
          : {
              ...block,
              tableCellText: {
                position: $head.before(),
                from: $head.start(),
                to: $head.end(),
              },
            },
      ])
      const selection = editing && localSelection(state.selection, editing)
      if (editing && selection) {
        current = {
          ...mounted,
          source: state,
          editing,
          content: { canvas: mounted.content.canvas, blocks: [block] },
          geometry: DecorationSet.empty,
          naturalFlow: true,
          parked: false,
        }
        view.updateState(
          EditorState.create({
            doc: editing.doc,
            selection,
            plugins: resizePlugins,
            storedMarks: state.storedMarks,
          }),
        )
        if (caretX !== undefined && selection instanceof TextSelection) {
          const position = editing.toSource(caretOnLine(view, caretX))
          if (position !== undefined && position !== $head.pos) {
            const head = state.doc.resolve(position)
            selectSourceText(TextSelection.between(extend ? state.selection.$anchor : head, head))
            source = options.readSource()
          }
        }
      }
    }
    options.requestRange({
      reason: 'selection',
      revision: source.revision,
      selection: source.state.selection,
      focus: true,
      caretX,
      extend,
      ...reveal,
    })
  }

  const commit = (source: SourceState, transaction: Transaction, projected: Transaction) => {
    const mounted = current
    const applied = options.dispatch(projected)
    if (!mounted || current !== mounted || !view) return
    const confirmed = options.readSource()
    if (needsGeometryPublication(projected) && confirmed.state.doc !== source.state.doc) return
    if (mounted.editing.source !== source.state.doc) return request('source', confirmed)
    if (
      !transaction.docChanged &&
      !transaction.selectionSet &&
      !transaction.storedMarksSet &&
      confirmed.state.doc === source.state.doc &&
      confirmed.state.selection.eq(source.state.selection) &&
      confirmed.state.storedMarks === source.state.storedMarks
    )
      return
    let visible = transaction
    if (!confirmed.state.doc.eq(projected.doc)) {
      const completed =
        applied &&
        applied[0] === projected &&
        applied.at(-1)?.doc === confirmed.state.doc &&
        projectViewportFollowUps(mounted.editing, view.state, transaction, applied.slice(1))
      if (!completed) return request('source', confirmed)
      visible = completed
    }
    if (
      transaction.docChanged &&
      !isViewportTableGeometryEdit(transaction) &&
      (source.state.selection instanceof AllSelection ||
        clippedTextSelection(source.state.selection, mounted.editing)) &&
      mounted.editing.sourceRange.to - mounted.editing.sourceRange.from !==
        source.state.doc.content.size
    )
      return continueAtCaret(confirmed)

    if (!showConfirmed(mounted, confirmed, visible)) {
      if (confirmed.state.selection instanceof NodeSelection) return
      // The owner has the edit. Keep the last measured window until a new
      // publication can place the resulting blocks rather than flowing them
      // at the canvas origin.
      continueAtCaret(confirmed)
    } else if (mounted.naturalFlow && transaction.docChanged) {
      options.requestRange({
        reason: 'selection',
        revision: confirmed.revision,
        selection: confirmed.state.selection,
        focus: true,
      })
    }
  }

  let nativeArrow: { selection: Selection; extend: boolean } | undefined
  const dispatchTransaction = (transaction: Transaction) => {
    const mounted = current
    if (!mounted || !view) return
    if (!transaction.docChanged && transaction.getMeta(columnResizingPluginKey)) {
      // Pointer hover/drag state is presentation-local. Only final geometry edits
      // pass through the document transaction projection below.
      view.updateState(view.state.apply(transaction))
      return
    }
    const source = options.readSource()
    if (transaction.docChanged && !editable()) return
    if (retired(mounted.stamp) && !view.composing && transaction.getMeta('composition') == null) {
      return request('layout', source)
    }
    if (source.state.doc !== mounted.editing.source) return request('source', source, transaction)
    if (
      mounted.parked &&
      (transaction.docChanged || !transaction.selectionSet) &&
      !isViewportTableGeometryEdit(transaction)
    )
      return request('selection', source, transaction)
    const projected = projectViewportTransaction(
      mounted.editing,
      source.state,
      transaction,
      view.state.selection,
    )
    if (!projected) return request('transaction', source, transaction)
    const arrow = nativeArrow
    nativeArrow = undefined
    const moved =
      arrow?.selection === source.state.selection &&
      transaction.selectionSet &&
      !transaction.docChanged &&
      !transaction.getMeta('pointer')
    if (
      moved &&
      arrow.extend &&
      projected.selection instanceof TextSelection &&
      clippedTextSelection(source.state.selection, mounted.editing)
    ) {
      projected.setSelection(
        TextSelection.between(arrow.selection.$anchor, projected.selection.$head),
      )
    }
    commit(source, transaction, projected)
    // Split paragraphs and tables can span more than one sheet while being
    // fully present in this bounded DOM. A native move can leave its clip.
    const clip = mounted.content.clip
    if (moved && clip && view && !view.isDestroyed) {
      const caret = view.coordsAtPos(view.state.selection.head)
      const bounds = view.dom.getBoundingClientRect()
      const scale = bounds.height / mounted.content.canvas.height
      const y =
        (caret.top + caret.bottom - 2 * bounds.top) / (2 * scale) + mounted.content.canvas.top
      if (y < clip.top || y >= clip.top + clip.height) {
        const updated = options.readSource()
        options.requestRange({
          reason: 'selection',
          revision: updated.revision,
          selection: updated.state.selection,
          focus: true,
        })
      }
    }
  }

  let pressedRange: { selection: TextSelection; x: number; y: number } | undefined

  // Commit a completed text click before a page publication can restore the
  // owner's old selection while Chromium's selectionchange is still pending.
  const commitClickedText: NonNullable<EditorProps['handleClickOn']> = (
    local,
    hit,
    node,
    _nodePos,
    event,
    direct,
  ) => {
    if (
      !direct ||
      !(node.isText || node.isTextblock) ||
      !(local.state.selection instanceof TextSelection) ||
      !local.editable ||
      local.composing ||
      sourceCompositionKey.getState(options.readSource().state) ||
      event.button !== 0 ||
      event.shiftKey ||
      event.altKey ||
      event.ctrlKey ||
      event.metaKey
    )
      return false
    const native = local.dom.ownerDocument.getSelection()
    if (!native?.focusNode || !local.dom.contains(native.focusNode)) return false
    const collapsingRange = !local.state.selection.empty
    let pos = local.posAtDOM(native.focusNode, native.focusOffset)
    if (!native.isCollapsed) {
      // A drag of just a few pixels can already select one character. Keep that
      // range. Only the original range, restored over this click by the previous
      // drag's timer, can be replaced with the text position we hit.
      const press = pressedRange
      if (
        !press ||
        !press.selection.eq(local.state.selection) ||
        !native.anchorNode ||
        !local.dom.contains(native.anchorNode) ||
        local.posAtDOM(native.anchorNode, native.anchorOffset) !== press.selection.anchor ||
        pos !== press.selection.head
      )
        return false
      const moved = event.clientX !== press.x || event.clientY !== press.y
      if (moved && hit >= press.selection.from && hit <= press.selection.to) return false
      pos = hit
    }
    const position = local.state.doc.resolve(pos)
    if (!position.parent.inlineContent) return false
    if (
      !collapsingRange &&
      (local.state.selection.head === pos || !position.sameParent(local.state.doc.resolve(hit)))
    )
      return false
    local.dispatch(
      local.state.tr
        .setSelection(TextSelection.create(local.state.doc, pos))
        .setMeta('pointer', true),
    )
    return collapsingRange
  }

  const commitPaintedCaret = (local: EditorView, event: MouseEvent): boolean => {
    const mounted = current
    const source = options.readSource()
    if (
      !mounted ||
      mounted.editing.source === source.state.doc ||
      mounted.pendingSource?.document !== source.state.doc ||
      !local.editable ||
      local.composing ||
      sourceCompositionKey.getState(source.state) ||
      event.button !== 0 ||
      event.detail !== 1 ||
      event.shiftKey ||
      event.altKey ||
      event.ctrlKey ||
      event.metaKey
    )
      return false
    const native = local.dom.ownerDocument.getSelection()
    const target = event.target
    if (
      !native?.isCollapsed ||
      !native.focusNode ||
      !local.dom.contains(native.focusNode) ||
      !(target instanceof Element) ||
      target.closest('[contenteditable]') !== local.dom ||
      target.closest('.doc-inline-pic')
    )
      return false
    const pos = local.posAtDOM(native.focusNode, native.focusOffset)
    const position = local.state.doc.resolve(pos)
    if (
      position.depth < 1 ||
      !position.parent.inlineContent ||
      !local.nodeDOM(position.before())?.contains(target)
    )
      return false
    // The browser clicked the still-visible paper. Translate its caret through
    // the accepted edits without installing provisional geometry or replaying a
    // document edit from that older surface.
    const oldPosition = mounted.editing.toSource(pos)
    if (oldPosition === undefined) return false
    const mapped = mounted.pendingSource.mapping.mapResult(oldPosition)
    const head = source.state.doc.resolve(mapped.pos)
    if (mapped.deleted || !head.parent.inlineContent) return false
    options.dispatch(
      source.state.tr.setSelection(TextSelection.between(head, head)).setMeta('pointer', true),
    )
    return false
  }

  const adoptParkedCaret = (local: EditorView, event: MouseEvent): boolean => {
    const owner = options.ownerEditor
    if (owner) {
      const plugin = multiSelectKey.get(owner.state)
      if (plugin?.props.handleDOMEvents?.mousedown?.call(plugin, owner.view, event)) return true
    }
    const selection = local.state.selection
    pressedRange =
      selection instanceof TextSelection && !selection.empty
        ? { selection, x: event.clientX, y: event.clientY }
        : undefined
    if (event.button === 0 && event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey) {
      const source = options.readSource()
      const head = hitTest({ left: event.clientX, top: event.clientY })?.pos
      if (
        head === undefined ||
        current?.editing.toLocal(source.state.selection.anchor) !== undefined
      )
        return false
      event.preventDefault()
      const selection = TextSelection.between(
        source.state.selection.$anchor,
        source.state.doc.resolve(head),
      )
      selectSourceText(selection)
      local.focus()
      return true
    }
    if (
      !current?.parked ||
      event.button !== 0 ||
      event.shiftKey ||
      event.altKey ||
      event.ctrlKey ||
      event.metaKey
    )
      return false
    const hit = local.posAtCoords({ left: event.clientX, top: event.clientY })
    if (!hit || current.editing.toSource(hit.pos) === undefined) return false
    const position = local.state.doc.resolve(hit.pos)
    if (position.parent.inlineContent)
      dispatchTransaction(
        local.state.tr
          .setSelection(TextSelection.create(local.state.doc, hit.pos))
          .setMeta('pointer', true),
      )
    return false
  }

  function selectSourceText(selection: Selection) {
    const mounted = current
    const source = options.readSource()
    if (!mounted || !view || selection.$from.doc !== source.state.doc) return
    options.dispatch(source.state.tr.setSelection(selection))
    if (current === mounted && view) showConfirmed(mounted, options.readSource(), view.state.tr)
  }

  const selectAll = (_view: EditorView, event: KeyboardEvent): boolean => {
    if (
      (!event.ctrlKey && !event.metaKey) ||
      event.shiftKey ||
      event.altKey ||
      event.key.toLowerCase() !== 'a'
    )
      return false
    const mounted = current
    if (!view || !mounted) return false
    const source = options.readSource()
    options.dispatch(source.state.tr.setSelection(new AllSelection(source.state.doc)))
    if (current !== mounted || !view) return true
    const confirmed = options.readSource()
    if (
      confirmed.state.doc === mounted.editing.source &&
      confirmed.state.selection instanceof AllSelection
    ) {
      current = { ...mounted, parked: false, source: confirmed.state }
      view.updateState(
        view.state.apply(view.state.tr.setSelection(new AllSelection(view.state.doc))),
      )
    } else request('source', confirmed)
    return true
  }

  const deleteDocumentSelection = (
    editor: EditorView,
    source: SourceState,
    mounted: typeof current,
    cut = false,
  ) => {
    if (
      !editor.editable ||
      !mounted ||
      current !== mounted ||
      mounted.editing.source !== source.state.doc ||
      !(
        editor.state.selection instanceof AllSelection ||
        clippedTextSelection(source.state.selection, mounted.editing)?.eq(editor.state.selection) ||
        fragmentedTableSelection(source.state.selection, editor.state.selection)
      ) ||
      options.readSource().state !== source.state ||
      !editable()
    )
      return
    if (source.state.selection instanceof CellSelection) {
      deleteCellSelection(source.state, (transaction) => {
        if (cut) transaction.setMeta('uiEvent', 'cut')
        options.dispatch(transaction)
      })
      return
    }
    // The owner's full selection is independent of page geometry.
    const transaction = source.state.tr.deleteSelection()
    if (cut) transaction.setMeta('uiEvent', 'cut')
    options.dispatch(transaction)
    const updated = options.readSource()
    if (updated.state.doc !== source.state.doc) continueAtCaret(updated)
  }

  const canRunHistory = () => !disposed && editable()

  const applyHistory = (command: Command) => {
    if (!canRunHistory()) return
    const source = options.readSource()
    const mounted = current
    // History belongs to the whole document and can target an unmounted page.
    command(source.state, (transaction) => {
      const applied = options.dispatch(transaction)
      if (disposed) return
      const updated = options.readSource()
      if (
        updated.state.doc === source.state.doc &&
        updated.state.selection.eq(source.state.selection)
      )
        return
      if (needsGeometryPublication(transaction) && updated.state.doc !== source.state.doc) return
      const accepted =
        applied ?? (transaction.doc === updated.state.doc ? [transaction] : undefined)
      if (
        mounted &&
        current === mounted &&
        view &&
        mounted.editing.source === source.state.doc &&
        !retired(mounted.stamp) &&
        accepted &&
        accepted[0] === transaction &&
        accepted.at(-1)?.doc === updated.state.doc
      ) {
        const visible = projectViewportFollowUps(
          mounted.editing,
          view.state,
          view.state.tr,
          accepted,
        )
        if (!visible || !showConfirmed(mounted, updated, visible)) {
          if (!(updated.state.selection instanceof NodeSelection)) continueAtCaret(updated)
          return
        }
      }
      // The caret can map to a mounted range that extends beyond the screen.
      request('selection', updated)
    })
  }

  const closeComposition = (
    source: SourceState,
    session = compositionSession,
  ): Transaction | undefined => {
    if (compositionSession === session) compositionSession = undefined
    if (session && sourceCompositionKey.getState(source.state)?.token === session)
      return source.state.tr.setMeta(sourceCompositionKey, null)
  }

  const settleInput = () => {
    if (!view || view.composing) return
    if (compositionSession) {
      const source = options.readSource()
      const transaction = closeComposition(source)
      // The browser may finish with no further DOM mutation. Let the source
      // finalize the input before a queued command reads its history.
      if (transaction) commit(source, view.state.tr, transaction)
    }
    for (const command of pendingHistory.splice(0)) applyHistory(command)
  }

  const runHistory = (command: Command) => {
    if (!endingComposition) applyHistory(command)
    else if (canRunHistory() && pendingHistory.push(command) === 1) {
      // ProseMirror may flush the final composition mutation in its own
      // microtask. Run after that flush and before another input task.
      window.queueMicrotask(() => window.queueMicrotask(settleInput))
    }
    return true
  }

  const undo = () => runHistory(undoNoScroll)
  const redo = () => runHistory(redoNoScroll)
  const historyKeyDown = keydownHandler({
    'Mod-z': undo,
    'Shift-Mod-z': redo,
    'Mod-y': redo,
    'Mod-я': undo,
    'Shift-Mod-я': redo,
  })

  const historyInput = (editor: EditorView, event: InputEvent) => {
    const command =
      event.inputType === 'historyUndo' ? undo : event.inputType === 'historyRedo' ? redo : null
    if (!command || editor.composing || event.isComposing) return false
    event.preventDefault()
    return command()
  }

  const handleKeyDown = (editor: EditorView, event: KeyboardEvent): boolean => {
    nativeArrow = undefined
    if (event.isComposing || editor.composing) return false
    if (historyKeyDown(editor, event)) return true
    if (selectAll(editor, event)) return true
    const source = options.readSource()
    const moveSelection = (selection: Selection, caretX?: number) => {
      selectSourceText(selection)
      const updated = options.readSource()
      if (current && current.editing.toLocal(selection.head) === undefined) {
        continueAtCaret(updated, caretX, event.shiftKey)
        return true
      }
      options.requestRange({
        reason: 'selection',
        revision: updated.revision,
        selection: updated.state.selection,
        focus: true,
        caretX,
        extend: event.shiftKey,
      })
      return true
    }
    if (
      !event.altKey &&
      (((event.ctrlKey || event.metaKey) && (event.key === 'Home' || event.key === 'End')) ||
        (event.metaKey && (event.key === 'ArrowUp' || event.key === 'ArrowDown'))) &&
      activeMap()
    ) {
      const position = options.documentBoundary?.(
        event.key === 'End' || event.key === 'ArrowDown' ? 'end' : 'start',
        event.shiftKey,
      )
      if (position === 'handled') return true
      if (position === undefined) return false
      const head = source.state.doc.resolve(position)
      return moveSelection(
        TextSelection.between(event.shiftKey ? source.state.selection.$anchor : head, head),
      )
    }
    const clipped = current && clippedTextSelection(source.state.selection, current.editing)
    if (
      clipped &&
      !event.shiftKey &&
      !event.altKey &&
      !event.metaKey &&
      !event.ctrlKey &&
      (event.key === 'ArrowLeft' || event.key === 'ArrowRight')
    ) {
      const forward = logicalDirection(editor, event.key === 'ArrowRight' ? 'right' : 'left') === 1
      const boundary = forward ? source.state.selection.$to : source.state.selection.$from
      return moveSelection(Selection.near(boundary, forward ? 1 : -1))
    }
    const fragmented = fragmentedTableSelection(source.state.selection, editor.state.selection)
    if ((clipped || fragmented) && (event.key === 'Backspace' || event.key === 'Delete')) {
      deleteDocumentSelection(editor, source, current)
      return true
    }
    const selectedAll = source.state.selection instanceof AllSelection
    const locallySelectedAll = editor.state.selection instanceof AllSelection
    if (
      (event.key !== 'Backspace' && event.key !== 'Delete') ||
      (!selectedAll && !locallySelectedAll)
    ) {
      const owner = options.ownerEditor
      if (
        !editable() ||
        !current ||
        (current.parked && !fragmented) ||
        current.editing.source !== source.state.doc
      )
        return false
      const arrow = arrowDirection(event)
      if (
        !event.altKey &&
        !event.metaKey &&
        !event.ctrlKey &&
        (arrow === 'left' || arrow === 'right')
      ) {
        const next = authoredPageBreakMove(
          source.state.selection,
          logicalDirection(editor, arrow),
          event.shiftKey,
        )
        if (next) return moveSelection(next)
      }
      // The normal Tiptap shortcuts operate on the authoritative selection.
      const handled =
        owner &&
        source.state.plugins.some(
          (plugin) => !!plugin.props.handleKeyDown?.call(plugin, owner.view, event),
        )
      if (handled) {
        const updated = options.readSource()
        if (arrow && !updated.state.selection.eq(source.state.selection))
          options.requestRange({
            reason: 'selection',
            revision: updated.revision,
            selection: updated.state.selection,
            focus: true,
          })
        return true
      }
      if (arrow && activeMap()) {
        const target = arrowAcrossWindow(
          editor,
          current.editing,
          source.state,
          arrow,
          event.shiftKey,
        )
        if (target) return moveSelection(target.selection, target.caretX)
        const horizontal = arrow === 'left' || arrow === 'right'
        const horizontalText = horizontal && source.state.selection instanceof TextSelection
        if (event.shiftKey && (clipped || horizontalText || (horizontal && current.naturalFlow))) {
          const extended = extendViewportArrow(editor, current.editing, source.state, arrow)
          if (extended) {
            if (clipped || current.naturalFlow) return moveSelection(extended)
            const local = localSelection(extended, current.editing)
            if (!local) return moveSelection(extended)
            // Commit while handling the key. Focus reconciliation can restore
            // the previous selection before the browser delivers selectionchange.
            nativeArrow = { selection: source.state.selection, extend: true }
            editor.dispatch(editor.state.tr.setSelection(local))
            return true
          }
        }
        nativeArrow = { selection: source.state.selection, extend: event.shiftKey }
      }
      return false
    }
    if (selectedAll !== locallySelectedAll) request('selection', source)
    else deleteDocumentSelection(editor, source, current)
    return true
  }

  const copySelection = (editor: EditorView, event: ClipboardEvent): boolean => {
    const owner = options.ownerEditor
    if (owner) {
      const plugin = multiSelectKey.get(owner.state)
      if (plugin) {
        const handlers = plugin.props.handleDOMEvents
        const handle = event.type === 'cut' ? handlers?.cut : handlers?.copy
        if (handle?.call(plugin, owner.view, event)) return true
      }
    }
    const source = options.readSource()
    const selectedAll = source.state.selection instanceof AllSelection
    const locallySelectedAll = editor.state.selection instanceof AllSelection
    const clipped = current && clippedTextSelection(source.state.selection, current.editing)
    const fragmented = fragmentedTableSelection(source.state.selection, editor.state.selection)
    if (!selectedAll && !locallySelectedAll && !clipped && !fragmented) return false
    event.preventDefault()
    const mounted = current
    if (selectedAll !== locallySelectedAll || mounted?.editing.source !== source.state.doc) {
      request('selection', source)
      return true
    }
    if (!event.clipboardData) return true
    try {
      const { doc, selection, schema } = source.state
      const { dom } = editor.serializeForClipboard(selection.content())
      const textSerializers = getTextSerializersFromSchema(schema)
      const text = selection.ranges
        .map(({ $from, $to }) => ({ from: $from.pos, to: $to.pos }))
        .sort((left, right) => left.from - right.from)
        .map((range) => getTextBetween(doc, range, { textSerializers }))
        .join('\n\n')
      event.clipboardData.setData('text/html', dom.innerHTML)
      event.clipboardData.setData('text/plain', text)
    } catch {
      return true
    }
    if (event.type === 'cut') deleteDocumentSelection(editor, source, mounted, true)
    return true
  }

  const startComposition = (activeView: EditorView) => {
    const source = options.readSource()
    if (
      activeView.editable &&
      (options.editable?.(source.state) ?? true) &&
      current?.editing.source === source.state.doc &&
      sourceCompositionKey.getState(source.state) === null
    ) {
      const session = Symbol()
      compositionSession = session
      options.dispatch(source.state.tr.setMeta(sourceCompositionKey, session))
      if (disposed || activeView.isDestroyed) {
        const transaction = closeComposition(options.readSource(), session)
        if (transaction) options.dispatch(transaction)
        return true
      }
    }
    return false
  }

  const finishComposition = () => {
    endingComposition = true
    // ProseMirror's microtask publishes the final DOM mutation first.
    window.queueMicrotask(() => window.queueMicrotask(settleInput))
    window.clearTimeout(compositionTimer)
    compositionTimer = window.setTimeout(() => {
      compositionTimer = undefined
      endingComposition = false
      if (view?.composing) return
      settleInput()
      if (!deferred) return
      const packet = deferred
      deferred = undefined
      if (
        !retired(packet) &&
        packet.revision === options.readSource().revision &&
        options.isCurrent?.(packet) !== false
      )
        paint(packet)
    }, 0)
    return false
  }

  const discardDepartedPrefix = (next: EditingViewport, source: SourceState) => {
    const mounted = current
    if (!mounted || !view || mounted.editing.source !== next.source) return
    if (mounted.naturalFlow) return
    const start = next.sourceRange.from
    const index = mounted.content.blocks.findIndex((block) => block.from === start)
    if (index < VIEW_REUSE_LOOKAHEAD || next.sourceRange.to <= mounted.editing.sourceRange.to)
      return
    const from = mounted.editing.toLocal(start)
    if (from === undefined || view.state.doc.resolve(from).depth !== 0) return

    const content = { ...mounted.content, blocks: mounted.content.blocks.slice(index) }
    const tail = createViewportEditing(next.source, content.blocks)
    const trim = view.state.tr.delete(0, from)
    if (!tail || !tail.doc.eq(trim.doc)) return

    // Keep the overlap as the suffix of the old view before adding new nodes.
    // The local trim never dispatches to the owner or changes the document.
    current = {
      ...mounted,
      content,
      editing: { ...tail, doc: trim.doc },
      geometry: mounted.geometry.map(trim.mapping, trim.doc),
      parked: !localSelection(source.state.selection, tail),
      source: source.state,
    }
    view.updateState(view.state.apply(trim))
  }

  const paint = (packet: ViewportPacket): 'applied' | 'needs-range' => {
    const { content } = packet
    const source = options.readSource()
    const stamp = { revision: packet.revision, publication: packet.publication }
    if (
      current?.source === source.state &&
      current.stamp.revision === packet.revision &&
      view?.editable === (options.editable?.(source.state) ?? true) &&
      (current.content === content || (!content.model && samePlacements(current.content, content)))
    ) {
      current.stamp = stamp
      options.onPublished?.(packet)
      return 'applied'
    }
    const measured = readWindow(source.state, content)
    if (!measured) {
      request('layout', source)
      return 'needs-range'
    }
    root.style.width = `${content.canvas.width}px`
    // A geometry publication for the same editable range updates placements.
    // Recreating the state here would also destroy active pointer plugins.
    const retained =
      view &&
      current?.editing.source === measured.source &&
      current.editing.sourceRange.from === measured.sourceRange.from &&
      current.editing.sourceRange.to === measured.sourceRange.to &&
      current.editing.localRange.from === measured.localRange.from &&
      current.editing.localRange.to === measured.localRange.to &&
      view.state.doc.eq(measured.doc)
        ? view.state
        : undefined
    const editing = retained ? { ...measured, doc: retained.doc } : measured
    const selection = localSelection(source.state.selection, editing)
    const storedMarks = selection ? source.state.storedMarks : null
    const state = retained
      ? retained.apply(
          retained.tr
            .setSelection(selection ?? Selection.atStart(editing.doc))
            .setStoredMarks(storedMarks),
        )
      : EditorState.create({ doc: editing.doc, selection, plugins: resizePlugins, storedMarks })
    discardDepartedPrefix(editing, source)
    current = {
      content,
      editing,
      geometry: placementDecorations(content, editing),
      parked: !selection,
      source: source.state,
      stamp,
    }
    const { beforePaste, ...clipboard } = options.clipboard ?? {}
    const props = {
      ...clipboard,
      clipboardTextSerializer: (_slice: unknown, local: EditorView) => {
        const { doc, schema, selection } = local.state
        const textSerializers = getTextSerializersFromSchema(schema)
        return [...selection.ranges]
          .sort((a, b) => a.$from.pos - b.$from.pos)
          .map(({ $from, $to }) =>
            getTextBetween(doc, { from: $from.pos, to: $to.pos }, { textSerializers }),
          )
          .join('\n\n')
      },
      state,
      attributes,
      editable,
      decorations,
      // The owner tracks the table drag across editing hosts. A native DOM
      // selectionchange during that drag must preserve the model rectangle.
      createSelectionBetween: (local: EditorView) =>
        tableEditingKey.getState(options.readSource().state) != null ? local.state.selection : null,
      nodeViews: options.nodeViews,
      handleKeyDown,
      handlePaste: (
        local: EditorView,
        event: ClipboardEvent,
        slice: Parameters<typeof pasteIntoTable>[2],
      ) => {
        const owner = options.ownerEditor
        const source = options.readSource()
        if (!owner || !fragmentedTableSelection(source.state.selection, local.state.selection))
          return clipboard.handlePaste?.(local, event, slice) ?? false
        if (!editable() || source.state.doc !== current?.editing.source) return true
        if (clipboard.handlePaste?.(owner.view, event, slice)) return true
        if (source.state.selection instanceof CellSelection)
          return pasteIntoTable(owner.view, event, slice)
        options.dispatch(
          source.state.tr
            .replaceSelection(slice)
            .setMeta('paste', true)
            .setMeta('uiEvent', 'paste'),
        )
        return true
      },
      handleTextInput: (local: EditorView, from: number, to: number, text: string) => {
        const source = options.readSource()
        if (fragmentedTableSelection(source.state.selection, local.state.selection)) {
          if (editable() && current?.editing.source === source.state.doc) {
            options.dispatch(source.state.tr.insertText(text))
            continueAtCaret(options.readSource())
          }
          return true
        }
        const owner = options.ownerEditor
        if (!owner || !isPhasedContentPending() || from !== to) return false
        const position = activeMap()?.toSource(from)
        return position !== undefined && bufferStreamingText(owner, position, position, text)
      },
      handleClick: (_view: EditorView, pos: number, event: MouseEvent) => {
        const owner = options.ownerEditor
        const position = activeMap()?.toSource(pos)
        if (!owner || position === undefined) return false
        const multi = multiSelectKey.get(owner.state)
        if (multi?.props.handleClick?.call(multi, owner.view, position, event)) return true
        const queue = aiQueueAnchorsKey.get(owner.state)
        return queue?.props.handleClick?.call(queue, owner.view, position, event) ?? false
      },
      handleClickOn: commitClickedText,
      handleDOMEvents: {
        ...(beforePaste ? { paste: beforePaste } : {}),
        focus: ownerFocusEvent('focus'),
        blur: ownerFocusEvent('blur'),
        mousedown: adoptParkedCaret,
        click: commitPaintedCaret,
        beforeinput: historyInput,
        compositionstart: startComposition,
        compositionend: finishComposition,
        copy: copySelection,
        cut: copySelection,
      },
      dispatchTransaction,
    }
    if (view) view.update(props)
    else {
      view = new EditorView(root, props)
      if (options.ownerEditor && options.selectionBand)
        stopSelectionBar = installSelectionBar(options.ownerEditor, {
          dom: view.dom,
          band: options.selectionBand,
        })
    }
    const borders = pictureBorders(view, content)
    if (borders.size) {
      current.geometry = placementDecorations(content, editing, borders)
      view.updateState(state)
    }
    positionTocLeaders(view, content)
    if (formattingMarksPluginKey.getState(source.state)?.meta.on) fitFormattingMarks(view.dom)
    options.onPublished?.(packet)
    return 'applied'
  }

  const activeMap = () => {
    const source = options.readSource()
    return current?.editing.source === source.state.doc && !retired(current.stamp)
      ? current.editing
      : undefined
  }
  const clipBounds = () => {
    if (!view || !current?.content.clip) return
    const { clip, canvas } = current.content
    const bounds = view.dom.getBoundingClientRect()
    const scale = bounds.width / canvas.width
    const top = bounds.top + (clip.top - canvas.top) * scale
    return { top, bottom: top + clip.height * scale }
  }
  const hitTest = (point: { left: number; top: number }) => {
    const editing = activeMap()
    const hit = editing && view?.posAtCoords(point)
    if (!hit || !editing) return null
    const pos = editing.toSource(hit.pos)
    return pos === undefined ? null : { pos, inside: editing.toSource(hit.inside) ?? -1 }
  }
  const nodeDOM = (position: number, editing = activeMap()) => {
    const local =
      editing?.projectedTables?.find(({ source }) => source === position)?.local ??
      editing?.toLocal(position)
    return local === undefined ? null : (view?.nodeDOM(local) ?? null)
  }
  const mappedView: Partial<EditorView> = {
    get dom() {
      return view?.dom ?? root
    },
    get root() {
      return view?.root ?? root.ownerDocument
    },
    get editable() {
      return view?.editable ?? false
    },
    get composing() {
      return view?.composing ?? false
    },
    focus: () => view?.focus(),
    hasFocus: () => view?.hasFocus() ?? false,
    posAtCoords: hitTest,
    endOfTextblock(direction, state = options.readSource().state) {
      const editing = activeMap()
      if (!view || !editing || editing.source !== state.doc) return false
      const selection = localSelection(state.selection, editing)
      if (!selection || editing.toSource(selection.head) !== state.selection.head) return false
      const local = selection.eq(view.state.selection)
        ? view.state
        : view.state.apply(view.state.tr.setSelection(selection))
      if (!view.endOfTextblock(direction, local)) return false
      const head = selection.$head
      // The cut in a projected paragraph is not the end of its source textblock.
      if (head.parent.isTextblock && state.selection.$head.parent.isTextblock) {
        const start = logicalDirection(view, direction, selection) < 0
        const end = start ? head.start() : head.end()
        return (
          editing.toSource(end) ===
          (start ? state.selection.$head.start() : state.selection.$head.end())
        )
      }
      return true
    },
    coordsAtPos(position, side) {
      const local = activeMap()?.toLocal(position)
      if (local === undefined || !view)
        throw new RangeError('Document position is outside the mounted body')
      return view.coordsAtPos(local, side)
    },
    nodeDOM,
    domAtPos(position, side) {
      const local = activeMap()?.toLocal(position)
      if (local === undefined || !view)
        throw new RangeError('Document position is outside the mounted body')
      return view.domAtPos(local, side)
    },
    posAtDOM(node, offset, bias) {
      const local = view?.posAtDOM(node, offset, bias)
      const position = local === undefined ? undefined : activeMap()?.toSource(local)
      if (position === undefined)
        throw new RangeError('DOM position does not belong to the mounted body')
      return position
    },
  }
  function submitSelection(
    selection: Selection,
    align?: 'caret' | 'node',
    focus?: boolean,
    scrollAlign?: ScrollLogicalPosition,
  ) {
    const source = options.readSource()
    if (selection.$from.doc !== source.state.doc) return
    const mounted = current
    const transaction = source.state.tr.setSelection(selection)
    if (!align) transaction.setMeta('addToHistory', false)
    options.dispatch(transaction)
    const updated = options.readSource()
    if (disposed) return
    // Install the authoritative caret before moving keyboard focus. A parked
    // DOM selection on the previous page cannot accept the next edit.
    if (focus && mounted && mounted.editing.toLocal(updated.state.selection.head) === undefined) {
      continueAtCaret(updated, undefined, undefined, { revealOnFallback: true, scrollAlign })
      view?.focus()
      return
    }
    if (mounted && view && activeMap()) showConfirmed(mounted, updated, view.state.tr)
    if (focus) view?.focus()
    options.requestRange({
      reason: 'navigation',
      revision: updated.revision,
      selection: updated.state.selection,
      target: align
        ? { from: updated.state.selection.from, to: updated.state.selection.to, align }
        : undefined,
      focus,
      revealOnFallback: !align,
      scrollAlign,
    })
  }
  const presentation: DocumentPresentation = {
    get dom() {
      return view?.dom ?? root
    },
    editorView: mappedView,
    focus: () => view?.focus(),
    boundsAt(position) {
      const local = activeMap()?.toLocal(position)
      return local === undefined ? undefined : view?.coordsAtPos(local, 1)
    },
    hitTest,
    scrollTo(from, to) {
      const source = options.readSource()
      options.requestRange({
        reason: 'navigation',
        revision: source.revision,
        selection: source.state.selection,
        target: { from, to, align: 'node' },
      })
    },
    select(selection, centerCaret) {
      submitSelection(selection, centerCaret ? 'caret' : 'node')
    },
    revealSelection(selection, focus, scrollAlign) {
      submitSelection(selection, undefined, focus, scrollAlign)
    },
  }
  let releasePresentation: (() => void) | undefined
  const activate = () => {
    if (options.ownerEditor) {
      releasePresentation?.()
      releasePresentation = mountDocumentPresentation(options.ownerEditor, presentation)
    }
  }
  root.addEventListener('pointerdown', activate, true)
  root.addEventListener('focusin', activate)
  return {
    activate,
    hitTest,
    pageEdge(end) {
      if (!current || !activeMap()) return
      const blocks = current.content.blocks
      return end ? blocks.at(-1)?.to : blocks[0]?.from
    },
    nodeDOM,
    previousNodeDOM(position, document) {
      const editing = current?.editing
      return editing?.source === document ? nodeDOM(position, editing) : null
    },
    toLocal: (position) => activeMap()?.toLocal(position),
    toSource: (position) => activeMap()?.toSource(position),
    clipBounds,
    reconcile(transactions, retainPaint) {
      const mounted = current
      const confirmed = options.readSource()
      if (
        !view ||
        !mounted ||
        !transactions.length ||
        transactions.at(-1)?.doc !== confirmed.state.doc ||
        mounted.source === confirmed.state
      )
        return
      const before = transactions[0].before
      if (
        transactions.some((tr) => tr.docChanged) &&
        (mounted.pendingSource?.document ?? mounted.editing.source) === before
      ) {
        const mapping = mounted.pendingSource?.mapping ?? new Mapping()
        for (const tr of transactions) mapping.appendMapping(tr.mapping)
        mounted.pendingSource = { document: confirmed.state.doc, mapping }
      }
      if (retainPaint || mounted.editing.source !== before) return
      const projected = projectViewportFollowUps(
        mounted.editing,
        view.state,
        view.state.tr,
        transactions,
      )
      if (projected) showConfirmed(mounted, confirmed, projected)
    },
    refreshPresentation() {
      const mounted = current
      const source = options.readSource()
      if (
        view &&
        mounted &&
        mounted.source !== source.state &&
        mounted.editing.source === source.state.doc &&
        !view.composing &&
        !endingComposition
      ) {
        showConfirmed(mounted, source, view.state.tr)
      }
    },
    get view() {
      return view
    },
    publish(packet) {
      if (
        disposed ||
        [packet.revision, packet.publication, packet.sequence].some(
          (value) => !Number.isSafeInteger(value) || value < 0,
        ) ||
        packet.revision !== options.readSource().revision ||
        retired(packet) ||
        (newest &&
          (packet.revision < newest.revision ||
            (packet.revision === newest.revision &&
              (packet.publication < newest.publication ||
                (packet.publication === newest.publication &&
                  packet.sequence <= newest.sequence)))))
      )
        return 'stale'
      newest = packet
      if (view?.composing || endingComposition) {
        deferred = packet
        return 'deferred'
      }
      deferred = undefined
      return paint(packet)
    },
    invalidate(publication, revision = options.readSource().revision) {
      if (
        disposed ||
        !Number.isSafeInteger(publication) ||
        publication < 0 ||
        revision !== options.readSource().revision ||
        (invalidated?.revision === revision && invalidated.publication >= publication)
      )
        return
      invalidated = { publication, revision }
      if (deferred && retired(deferred)) deferred = undefined
    },
    destroy() {
      if (disposed) return
      disposed = true
      releasePresentation?.()
      stopSelectionBar?.()
      window.clearTimeout(compositionTimer)
      pendingHistory.length = 0
      deferred = undefined
      current = undefined
      view?.destroy()
      view = undefined
      root.remove()
      if (compositionSession) {
        const transaction = closeComposition(options.readSource())
        if (transaction) options.dispatch(transaction)
      }
    },
  }
}
