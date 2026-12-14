import type { EditorState, PluginKey } from '@tiptap/pm/state'
import { Mapping, StepMap } from '@tiptap/pm/transform'
import { Decoration } from '@tiptap/pm/view'
import { aiQueueAnchorsKey } from './ai-queue-anchors'
import { balloonMarkersKey } from './balloon-markers'
import { pendingCommentPluginKey, searchPluginKey } from './decoration-extensions'
import { listNumberingKey } from './extensions'
import { formattingMarksPluginKey } from './formatting-marks'
import { inactiveSelectionKey } from './inactive-selection'
import { multiSelectKey } from './multi-select'
import type { MappableDecoration } from './model-measure-window'
import type { EditingViewport, ViewportModelBlock } from './viewport-editing'

export type ViewportDecorations = readonly {
  from: number
  to: number
  through: number
  attrs: Record<string, string>
  inline: boolean
}[]

const sourcePresentation: readonly PluginKey[] = [
  balloonMarkersKey,
  formattingMarksPluginKey,
  inactiveSelectionKey,
  aiQueueAnchorsKey,
  listNumberingKey,
  multiSelectKey,
  pendingCommentPluginKey,
  searchPluginKey,
]

/** Source editor UI keeps its original widgets, selection and anchor metadata. */
export function projectEditorDecorations(
  state: EditorState,
  editing: EditingViewport,
): Decoration[] {
  const { from, to } = editing.sourceRange
  const mapping = new Mapping()
  if (to < state.doc.content.size)
    mapping.appendMap(new StepMap([to, state.doc.content.size - to, 0]))
  if (from) mapping.appendMap(new StepMap([0, from, 0]))
  if (editing.localRange.from) mapping.appendMap(StepMap.offset(editing.localRange.from))
  const result: Decoration[] = []
  for (const key of sourcePresentation) {
    const plugin = key.get(state)
    plugin?.props.decorations
      ?.call(plugin, state)
      ?.forEachSet((set) => {
        for (const source of set.find(from, to)) {
          const mapped = (source as MappableDecoration).map(mapping, 0, 0)
          if (mapped) result.push(mapped)
        }
      })
  }
  return result
}

export function projectViewportDecorations(
  decorations: ViewportDecorations,
  editing: EditingViewport,
  blocks: readonly ViewportModelBlock[],
): Decoration[] {
  const result: Decoration[] = []
  if (decorations.length === 0) return result
  const clipped = new Map<number, { to: number; localFrom: number; localTo: number }>()
  editing.doc.forEach((node, localFrom, index) => {
    const block = blocks[index]
    const cell = block.tableCellText
    if (cell) {
      const paragraph = editing.source.nodeAt(cell.position)
      if (paragraph)
        clipped.set(cell.position, {
          to: cell.position + paragraph.nodeSize,
          localFrom,
          localTo: localFrom + node.nodeSize,
        })
    } else if (block.pictures)
      clipped.set(block.from, { to: block.to, localFrom, localTo: localFrom + node.nodeSize })
  })
  for (const span of decorations) {
    const from = editing.toLocal(span.from)
    const to = editing.toLocal(span.to)
    if (span.inline) {
      if (from !== undefined && to !== undefined && from < to)
        result.push(Decoration.inline(from, to, span.attrs))
      continue
    }
    if (from !== undefined && to !== undefined && from < to) {
      result.push(Decoration.node(from, to, span.attrs))
    } else {
      const paragraph = clipped.get(span.from)
      if (paragraph?.to === span.to)
        result.push(Decoration.node(paragraph.localFrom, paragraph.localTo, span.attrs))
    }
  }
  return result
}
