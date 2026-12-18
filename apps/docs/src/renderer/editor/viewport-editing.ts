import { Fragment, type Node as PmNode } from '@tiptap/pm/model'
import {
  AllSelection,
  NodeSelection,
  TextSelection,
  type EditorState,
  type Selection,
  type Transaction,
} from '@tiptap/pm/state'
import {
  AddMarkStep,
  AddNodeMarkStep,
  AttrStep,
  Mapping,
  RemoveMarkStep,
  RemoveNodeMarkStep,
  ReplaceAroundStep,
  ReplaceStep,
  StepMap,
  type Mappable,
  type Step,
} from '@tiptap/pm/transform'
import { COMMIT_GEOMETRY, HOLD_GEOMETRY_PAINT } from './geometry-edit'
import { DRAWING_GROUP_TRANSLATIONS } from './drawing-group'
import { PHASED_APPEND } from './streaming-tail-guard'
import { projectSelectedBox } from './selected-box'

interface ModelRange {
  readonly from: number
  readonly to: number
}

export interface ViewportModelBlock extends ModelRange {
  readonly pictures?: readonly ModelRange[]
  readonly paragraph?: ModelRange
  readonly tableRows?: ModelRange
  /** The active text within a cell. The outer range identifies the authored table. */
  readonly tableCellText?: ModelRange & { readonly position: number }
}

export interface EditingViewport {
  readonly source: PmNode
  readonly doc: PmNode
  readonly sourceRange: ModelRange
  readonly localRange: ModelRange
  readonly cellTextblock?: number
  readonly projectedTables?: readonly { source: number; local: number }[]
  toSource(position: number): number | undefined
  toLocal(position: number): number | undefined
}

function tableCellEditing(source: PmNode, block: ViewportModelBlock): EditingViewport | undefined {
  const range = block.tableCellText
  if (
    !range ||
    block.pictures ||
    block.paragraph ||
    !Number.isInteger(range.position) ||
    range.position < 0 ||
    range.position <= block.from ||
    range.position >= source.content.size
  )
    return
  const position = source.resolve(range.position)
  const paragraph = position.nodeAfter
  if (
    position.depth !== 3 ||
    position.node(1).type.name !== 'docTable' ||
    position.before(1) !== block.from ||
    position.after(1) !== block.to ||
    position.node(2).type.name !== 'docTableRow' ||
    !['docTableCell', 'docTableHeader'].includes(position.parent.type.name) ||
    position.parent.attrs.gridGap ||
    position.parent.attrs.mergeGap ||
    paragraph?.type.name !== 'docParagraph' ||
    !contains(
      { from: range.position + 1, to: range.position + paragraph.nodeSize - 1 },
      range.from,
    ) ||
    !contains({ from: range.from, to: range.position + paragraph.nodeSize - 1 }, range.to) ||
    (range.from === range.to && paragraph.content.size > 0)
  )
    return

  const content = Fragment.from(
    paragraph.cut(range.from - range.position - 1, range.to - range.position - 1),
  )
  if (!source.type.validContent(content)) return
  const doc = source.copy(content)
  const sourceRange = { from: range.from, to: range.to }
  const localRange = { from: 1, to: doc.content.size - 1 }
  const offset = sourceRange.from - localRange.from
  return {
    source,
    doc,
    sourceRange,
    localRange,
    cellTextblock: range.position,
    toSource: (position) => (contains(localRange, position) ? position + offset : undefined),
    toLocal: (position) => (contains(sourceRange, position) ? position - offset : undefined),
  }
}

function representedContent(viewport: EditingViewport, document: PmNode, from: number, to: number) {
  const position = viewport.cellTextblock
  if (position === undefined) return document.slice(from, to, true).content
  const paragraph = document.nodeAt(position)
  if (
    paragraph?.type.name !== 'docParagraph' ||
    from < position + 1 ||
    to > position + paragraph.nodeSize - 1
  )
    return
  return Fragment.from(paragraph.cut(from - position - 1, to - position - 1))
}

function pictureRange(block: ViewportModelBlock, paragraph: PmNode): ModelRange | undefined {
  const { pictures } = block
  if (!pictures?.length || paragraph.type.name !== 'docParagraph') return
  let selected = 0
  let position = block.from + 1
  for (let index = 0; index < paragraph.childCount; index++) {
    const child = paragraph.child(index)
    if (child.type.name !== 'docInlineImage' || child.attrs.wrap || child.attrs.rule) return
    const next = position + child.nodeSize
    const picture = pictures[selected]
    if (picture?.from === position) {
      if (picture.to !== next || (selected > 0 && position !== pictures[selected - 1].to)) return
      selected++
    }
    position = next
  }
  if (selected === pictures.length) return { from: pictures[0].from, to: pictures[selected - 1].to }
}

/** A clipped paragraph can contribute either outer edge of the contiguous range. */
export function createViewportEditing(
  source: PmNode,
  blocks: readonly ViewportModelBlock[],
): EditingViewport | undefined {
  if (blocks.length === 1 && blocks[0].tableCellText) return tableCellEditing(source, blocks[0])
  const first = blocks[0]?.from
  if (first === undefined || !Number.isInteger(first) || first < 0 || first >= source.content.size)
    return
  const start = source.resolve(first)
  if (start.depth !== 0) return
  let position = first
  let from = first
  let to = first
  for (let index = 0; index < blocks.length; index++) {
    const block = blocks[index]
    if (block.tableCellText) return
    const node = source.maybeChild(start.index() + index)
    if (!node || block.from !== position || block.to !== position + node.nodeSize) return
    position = block.to
    to = position
    const { pictures, paragraph, tableRows } = block
    if (!pictures && !paragraph && !tableRows) continue
    if ((pictures && paragraph) || (tableRows && (pictures || paragraph))) return
    const clip = pictures ? pictureRange(block, node) : (tableRows ?? paragraph)
    if (
      !clip ||
      !Number.isInteger(clip.from) ||
      !Number.isInteger(clip.to) ||
      clip.from < block.from + 1 ||
      clip.to > block.to - 1 ||
      clip.from >= clip.to ||
      (paragraph &&
        (node.type.name !== 'docParagraph' || !node.firstChild?.isText || node.childCount !== 1)) ||
      (tableRows &&
        (node.type.spec.tableRole !== 'table' ||
          source.resolve(clip.from).depth !== 1 ||
          source.resolve(clip.to).depth !== 1))
    )
      return
    if (clip.from > block.from + 1) {
      if (index !== 0) return
      from = clip.from
    }
    if (clip.to < block.to - 1) {
      if (index !== blocks.length - 1) return
      to = clip.to
    }
  }
  const slice = source.slice(from, to, true)
  if (!source.type.validContent(slice.content)) return
  const doc = source.copy(slice.content)
  const sourceRange = { from, to }
  const localRange = { from: slice.openStart, to: doc.content.size - slice.openEnd }
  const offset = from - localRange.from
  const projectedTables: { source: number; local: number }[] = []
  doc.forEach((_node, local, i) => {
    if (blocks[i].tableRows) projectedTables.push({ source: blocks[i].from, local })
  })
  return {
    source,
    doc,
    sourceRange,
    localRange,
    ...(projectedTables.length && { projectedTables }),
    toSource: (position) => (contains(localRange, position) ? position + offset : undefined),
    toLocal: (position) => (contains(sourceRange, position) ? position - offset : undefined),
  }
}

const contains = (range: ModelRange, position: number) =>
  Number.isInteger(position) && position >= range.from && position <= range.to

/** Native selection in this page when the owner also selects text on another page. */
export function clippedTextSelection(selection: Selection, viewport: EditingViewport) {
  const { from, to } = viewport.sourceRange
  if (
    !(selection instanceof TextSelection) ||
    selection.empty ||
    (selection.from >= from && selection.to <= to) ||
    selection.to < from ||
    selection.from > to
  )
    return
  const local = (pos: number) =>
    viewport.doc.resolve(viewport.toLocal(Math.max(from, Math.min(to, pos)))!)
  return TextSelection.between(local(selection.anchor), local(selection.head))
}

function affectedRange(step: Step, doc: PmNode): ModelRange | undefined {
  if (
    step instanceof ReplaceStep ||
    step instanceof ReplaceAroundStep ||
    step instanceof AddMarkStep ||
    step instanceof RemoveMarkStep
  ) {
    return step
  }
  if (
    step instanceof AttrStep ||
    step instanceof AddNodeMarkStep ||
    step instanceof RemoveNodeMarkStep
  ) {
    const node = doc.nodeAt(step.pos)
    if (node) return { from: step.pos, to: step.pos + node.nodeSize }
  }
}

function preservesClippedParagraph(step: ReplaceStep | ReplaceAroundStep, doc: PmNode): boolean {
  if (!(step instanceof ReplaceStep) || step.slice.openStart || step.slice.openEnd) return false
  const start = doc.resolve(step.from)
  if (!start.parent.inlineContent || !start.sameParent(doc.resolve(step.to))) return false
  let inline = true
  step.slice.content.forEach((node) => {
    if (!node.isInline) inline = false
  })
  return inline
}

/** A window translates coordinates, it does not insert or delete tokens.
 * StepMap.offset marks local position zero as deletedAfter, dropping attribute
 * edits at the very first represented node. */
function translatePositions(offset: number): Mappable {
  return {
    map: (position) => position + offset,
    mapResult: (position) => StepMap.empty.mapResult(position + offset),
  }
}

const tableGeometryAttributes = new Set([
  'tblAutoFit',
  'tblAutoFitEdited',
  'widthPx',
  'widthPct',
  'colWidthsPct',
  'gridWidthsPx',
  'tblFloatSource',
  'tblFloatSuppressed',
  'tblFloatEdited',
  'tblFloatXTwips',
  'tblFloatXSpec',
  'tblFloatXEdited',
  'tblFloatYTwips',
  'tblFloatYSpec',
  'indentTwips',
  'authoredIndentTwips',
  'tblAlign',
])

export function changesOnlyTableGeometry(transaction: Transaction): boolean {
  return (
    transaction.docChanged &&
    transaction.steps.every((step, index) => {
      if (!(step instanceof AttrStep)) return false
      const node = transaction.docs[index].nodeAt(step.pos)
      const role = node?.type.spec.tableRole
      if (role === 'table') return tableGeometryAttributes.has(step.attr)
      if (role === 'row') return step.attr === 'heightTwips' || step.attr === 'heightRule'
      return (role === 'cell' || role === 'header_cell') && step.attr === 'colwidth'
    })
  )
}

/** Geometry handles edit a visible table without moving the document caret. */
export function isViewportTableGeometryEdit(transaction: Transaction): boolean {
  return (
    !transaction.selectionSet &&
    !transaction.storedMarksSet &&
    changesOnlyTableGeometry(transaction)
  )
}

/** A markup replacement of the same authored leaf still owns its measured slot. */
export function viewportPlacementMapping(transaction: Transaction): Mapping {
  const mapping = new Mapping()
  for (const [index, step] of transaction.steps.entries()) {
    if (step instanceof ReplaceStep && step.to === step.from + 1 && step.slice.size === 1) {
      const before = transaction.docs[index].nodeAt(step.from)
      const after = step.slice.content.firstChild
      if (
        before?.isLeaf &&
        after?.type === before.type &&
        before.attrs.docxIndex != null &&
        before.attrs.docxIndex === after.attrs.docxIndex &&
        before.attrs.blockType === after.attrs.blockType
      )
        continue
    }
    mapping.appendMap(step.getMap())
  }
  return mapping
}

/** These edits need a new measured page even if their text positions survive. */
export function needsGeometryPublication(transaction: Transaction): boolean {
  if (!transaction.docChanged) return false
  if (transaction.getMeta(HOLD_GEOMETRY_PAINT)) return true
  if (
    transaction.steps.some(
      (step) => step instanceof AttrStep && step.attr === DRAWING_GROUP_TRANSLATIONS,
    )
  )
    return true
  if (!transaction.getMeta(COMMIT_GEOMETRY)) return false
  return viewportPlacementMapping(transaction).maps.some((map) => {
    let changed = false
    map.forEach(() => {
      changed = true
    })
    return changed
  })
}

/** Replay supported steps only against the exact source revision the window
 * represents. The caller owns dispatch, history, and publishing the next window. */
export function projectViewportTransaction(
  viewport: EditingViewport,
  authoritative: EditorState,
  local: Transaction,
  initialSelection?: Selection,
): Transaction | undefined {
  if (authoritative.doc !== viewport.source || local.before !== viewport.doc) return
  if (!local.docChanged && !local.selectionSet && !local.storedMarksSet) return

  const selectedAll = authoritative.selection instanceof AllSelection
  const tableGeometry = isViewportTableGeometryEdit(local)
  const clipped = tableGeometry
    ? undefined
    : clippedTextSelection(authoritative.selection, viewport)
  if (local.docChanged && clipped) {
    const step = local.steps[0]
    if (
      !initialSelection?.eq(clipped) ||
      local.steps.length !== 1 ||
      !(step instanceof ReplaceStep) ||
      step.from !== clipped.from ||
      step.to !== clipped.to ||
      step.toJSON().structure === true
    )
      return
    return finishViewportTransaction(
      authoritative.tr.setTime(local.time).replaceSelection(step.slice),
      local,
    )
  }
  const locallySelectedAll = initialSelection instanceof AllSelection
  if (local.docChanged && !tableGeometry && selectedAll !== locallySelectedAll) return
  if (local.docChanged && !tableGeometry && selectedAll) {
    const step = local.steps[0]
    // The visible AllSelection represents the owner's entire document. A
    // whole-window replacement must use the same scope, even off screen.
    if (
      local.steps.length !== 1 ||
      !(step instanceof ReplaceStep) ||
      step.toJSON().structure === true ||
      step.from !== 0 ||
      step.to !== local.before.content.size
    )
      return
    const result = authoritative.tr.setTime(local.time)
    const replacing = new ReplaceStep(0, authoritative.doc.content.size, step.slice)
    if (result.maybeStep(replacing).failed || !result.doc.eq(local.doc)) return
    result.setSelection(local.selection.map(result.doc, new Mapping()))
    return finishViewportTransaction(result, local)
  }

  const localStart = viewport.localRange.from
  const clippedEnd = viewport.doc.content.size - viewport.localRange.to
  const offset = viewport.sourceRange.from - localStart
  const mapping = translatePositions(offset)
  const result = authoritative.tr.setTime(local.time)
  for (let index = 0; index < local.steps.length; index++) {
    const step = local.steps[index]
    if (tableGeometry && step instanceof AttrStep) {
      const table = viewport.projectedTables?.find(({ local }) => local === step.pos)
      if (table) {
        if (result.maybeStep(new AttrStep(table.source, step.attr, step.value)).failed) return
        continue
      }
    }
    const before = local.docs[index]
    const range = affectedRange(step, before)
    const size = before.content.size
    if (!range || range.from < localStart || range.to > size - clippedEnd) return
    if (step instanceof ReplaceStep || step instanceof ReplaceAroundStep) {
      if (range.from === 0 && offset > 0) return
      if (range.to === size && offset + size < result.doc.content.size) return
      const reachesClippedParagraph =
        (localStart > 0 && range.from < before.firstChild!.nodeSize) ||
        (clippedEnd > 0 && range.to > size - before.lastChild!.nodeSize)
      if (reachesClippedParagraph && !preservesClippedParagraph(step, before)) return
    }
    const mapped = step.map(mapping)
    if (!mapped || result.maybeStep(mapped).failed) return
  }

  const localEnd = local.doc.content.size - clippedEnd
  const representedFrom = viewport.sourceRange.from
  const representedTo = localEnd + offset
  if (representedTo > result.doc.content.size) return
  if (
    local.docChanged &&
    !representedContent(viewport, result.doc, representedFrom, representedTo)?.eq(local.doc.content)
  )
    return

  if (tableGeometry) {
    if (authoritative.storedMarks) result.setStoredMarks(authoritative.storedMarks)
    return finishViewportTransaction(result, local)
  }

  const selection = local.selection
  if (selection instanceof NodeSelection) {
    const table = viewport.projectedTables?.find(({ local }) => local === selection.from)
    if (table && result.doc.nodeAt(table.source)?.type.spec.tableRole === 'table') {
      result.setSelection(NodeSelection.create(result.doc, table.source))
      return finishViewportTransaction(result, local)
    }
  }
  if (
    selection instanceof AllSelection &&
    (representedFrom !== 0 || representedTo !== result.doc.content.size)
  )
    return
  const represented = { from: localStart, to: localEnd }
  if (!contains(represented, selection.anchor) || !contains(represented, selection.head)) return
  if (selection.ranges.some(({ $from, $to }) => $from.pos < localStart || $to.pos > localEnd))
    return
  const mappedSelection = selection.map(result.doc, mapping)
  if (
    mappedSelection.anchor !== selection.anchor + offset ||
    mappedSelection.head !== selection.head + offset ||
    mappedSelection.constructor !== selection.constructor
  )
    return
  result.setSelection(mappedSelection)
  return finishViewportTransaction(result, local)
}

/** Mirror the source's accepted edits when they all fit in the actual window. */
export function projectViewportFollowUps(
  viewport: EditingViewport,
  state: EditorState,
  submitted: Transaction,
  followUps: readonly Transaction[],
): Transaction | undefined {
  const last = followUps.at(-1)
  if (!last || state.doc !== submitted.before) return
  const from = viewport.sourceRange.from
  const offset = from - viewport.localRange.from
  const clippedEnd = viewport.doc.content.size - viewport.localRange.to
  const mapping = translatePositions(-offset)
  const result = state.tr
  for (const step of submitted.steps) result.step(step)
  for (const followUp of followUps) {
    for (const [index, step] of followUp.steps.entries()) {
      const before = followUp.docs[index]
      // Import grows the available source beyond the current paper. A view
      // that reached the old input boundary keeps just its measured range.
      if (
        followUp.getMeta(PHASED_APPEND) &&
        step instanceof ReplaceStep &&
        step.from === step.to &&
        step.from === before.content.size
      )
        continue
      if (step instanceof AttrStep) {
        const table = viewport.projectedTables?.find(({ source }) => source === step.pos)
        if (table) {
          if (result.maybeStep(new AttrStep(table.local, step.attr, step.value)).failed) return
          continue
        }
      }
      const range = affectedRange(step, before)
      const end = offset + result.doc.content.size - clippedEnd
      if (!range || range.from < from || range.to > end) return
      const local = step.map(mapping)
      if (!local || result.maybeStep(local).failed) return
    }
  }
  const to = offset + result.doc.content.size - clippedEnd
  if (
    to > last.doc.content.size ||
    !representedContent(viewport, last.doc, from, to)?.eq(result.doc.content)
  )
    return
  return result
}

function finishViewportTransaction(result: Transaction, local: Transaction): Transaction {
  projectSelectedBox(local, result)
  if (local.storedMarksSet) result.setStoredMarks(local.storedMarks)
  const addToHistory = local.getMeta('addToHistory')
  if (typeof addToHistory === 'boolean') result.setMeta('addToHistory', addToHistory)
  const composition = local.getMeta('composition')
  if (Number.isInteger(composition)) result.setMeta('composition', composition)
  const uiEvent = local.getMeta('uiEvent')
  if (uiEvent === 'paste' || uiEvent === 'cut' || uiEvent === 'drop')
    result.setMeta('uiEvent', uiEvent)
  if (local.getMeta('pointer') === true) result.setMeta('pointer', true)
  if (local.getMeta(COMMIT_GEOMETRY)) result.setMeta(COMMIT_GEOMETRY, true)
  const hold = local.getMeta(HOLD_GEOMETRY_PAINT)
  if (hold) result.setMeta(HOLD_GEOMETRY_PAINT, hold)
  return result
}
