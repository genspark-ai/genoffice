import { Fragment, type Node as PmNode } from '@tiptap/pm/model'
import { EditorState, Plugin } from '@tiptap/pm/state'
import { tableEditingKey } from '@tiptap/pm/tables'
import { Mapping, StepMap } from '@tiptap/pm/transform'
import { DecorationSet, EditorView, type Decoration, type EditorProps } from '@tiptap/pm/view'
import { paginationGapsKey, rowFillKey, rowFillPlugin } from './pagination-gaps'
import { inlinePictureCaretKey } from './inline-picture-caret'
import { windowTypography } from './window-typography'

type PresentationProps = Pick<EditorProps, 'attributes' | 'nodeViews' | 'markViews' | 'decorations'>

/** DecorationSet.map walks all removed subtrees, including every decoration
 * outside the measurement window. Its individual Decoration.map operation
 * uses the same widget side, inclusive edge and deletion rules. This method
 * is present in the pinned PM implementation but omitted from its public .d.ts. */
export interface MappableDecoration extends Decoration {
  map(mapping: Mapping, offset: number, oldOffset: number): Decoration | null
}

function indexDecorations(props: PresentationProps, source: EditorState) {
  const entries: { span: Decoration; through: number }[] = []
  props.decorations?.(source)?.forEachSet((set) => {
    for (const span of set.find()) entries.push({ span, through: span.to })
  })
  if (!entries.length) return undefined
  entries.sort((a, b) => a.span.from - b.span.from)
  for (let i = 1; i < entries.length; i++)
    entries[i].through = Math.max(entries[i].through, entries[i - 1].through)

  return (doc: PmNode, from: number, to: number, mapping: Mapping) => {
    let lo = 0
    let hi = entries.length
    while (lo < hi) {
      const mid = (lo + hi) >>> 1
      if (entries[mid].through < from) lo = mid + 1
      else hi = mid
    }
    const local: Decoration[] = []
    for (let i = lo; i < entries.length && entries[i].span.from <= to; i++) {
      const span = entries[i].span
      if (span.to < from) continue
      const projected = (span as MappableDecoration).map(mapping, 0, 0)
      if (projected) local.push(projected)
    }
    return DecorationSet.create(doc, local)
  }
}

export interface MountedModelWindow {
  /** Positions in this view are local. Adding sourceFrom gives the source position. */
  view: EditorView
  sourceFrom: number
  sourceTo: number
}

const offsetsByDocument = new WeakMap<PmNode, number[]>()

export function modelBlockOffsets(doc: PmNode): readonly number[] {
  let offsets = offsetsByDocument.get(doc)
  if (!offsets) {
    offsets = []
    const positions = offsets
    doc.forEach((_node, pos) => positions.push(pos))
    positions.push(doc.content.size)
    offsetsByDocument.set(doc, positions)
  }
  return offsets
}

export function modelBlockOrdinal(doc: PmNode, pos: number): number | undefined {
  const offsets = modelBlockOffsets(doc)
  let start = 0
  let end = doc.childCount
  while (start < end) {
    const index = (start + end) >>> 1
    if (offsets[index] < pos) start = index + 1
    else end = index
  }
  return start < doc.childCount && offsets[start] === pos ? start : undefined
}

/** Attribute-only edits preserve every top-level source offset. */
export function reuseModelMeasureOffsets(before: PmNode, after: PmNode) {
  const offsets = offsetsByDocument.get(before)
  if (offsets) offsetsByDocument.set(after, offsets)
}

/** One immutable model revision, one mounted range of complete top-level
 * blocks. The host supplies the document's presentation CSS and content width.
 * Supply Tiptap's node/mark view factories in props. Source plugin decorations
 * spanning blocks are evaluated against the full state once. Block-local
 * typography is evaluated only for the range being mounted.
 * Widget providers must produce independent DOM for each view. */
export function createModelMeasureWindow(
  host: HTMLElement,
  source: EditorState,
  props: PresentationProps = {},
) {
  const blockOffsets = modelBlockOffsets(source.doc)
  // Page-gap widget constructors transfer the owner's header, footer, note and
  // repeated-row elements into their paper. That paper belongs to the live
  // editor. Row-fill and float-shift decorations describe real flow geometry.
  const gaps = paginationGapsKey.get(source)
  const sourceRows = rowFillKey.get(source)
  // Cell highlights and the picture caret belong to the live selection.
  const tableSelection = tableEditingKey.get(source)
  const pictureCaret = inlinePictureCaretKey.get(source)
  const projectRows = indexDecorations(sourceRows?.props ?? {}, source)
  const presentation = source.plugins
    .filter(
      (plugin) =>
        plugin !== gaps &&
        plugin !== sourceRows &&
        plugin !== tableSelection &&
        plugin !== pictureCaret,
    )
    .map((plugin) => ({ props: plugin.props, build: windowTypography(plugin) }))
  const prepareDecorations: Array<
    (doc: PmNode, from: number, to: number, mapping: Mapping) => void
  > = []
  // Editing commands, input rules and empty decoration providers have no
  // presentation in this immutable revision. Static props and plugin identities
  // can be shared by every range of the revision.
  const plugins: Plugin[] = []
  const externalPresentation: Array<{
    attributes: unknown
    nodeViews: unknown
    markViews: unknown
    project?: ReturnType<typeof indexDecorations>
  }> = []
  for (const { props: provider, build } of [{ props, build: undefined }, ...presentation]) {
    const rootAttributes =
      typeof provider.attributes === 'function' ? provider.attributes(source) : provider.attributes
    // An inert measuring view cannot acquire the live editor's tab stop.
    // Its effective attributes are identical before and after the editor focuses.
    const { tabindex: _tabindex, ...measuredAttributes } = rootAttributes ?? {}
    const attributes = Object.keys(measuredAttributes).length ? measuredAttributes : undefined
    const global = build ? undefined : indexDecorations(provider, source)
    const project = build ?? global
    externalPresentation.push({
      attributes,
      nodeViews: provider.nodeViews,
      markViews: provider.markViews,
      project: global,
    })
    if (!attributes && !provider.nodeViews && !provider.markViews && !project) continue
    const viewProps: PresentationProps = {
      attributes,
      nodeViews: provider.nodeViews,
      markViews: provider.markViews,
    }
    if (project) {
      const sets = new WeakMap<PmNode, DecorationSet>()
      prepareDecorations.push((doc, from, to, mapping) =>
        sets.set(doc, project(doc, from, to, mapping)),
      )
      viewProps.decorations = (state) => sets.get(state.doc)
    }
    plugins.push(new Plugin({ props: viewProps }))
  }
  let view: EditorView | undefined

  function range(firstBlock: number, endBlock: number) {
    if (
      !Number.isInteger(firstBlock) ||
      !Number.isInteger(endBlock) ||
      firstBlock < 0 ||
      endBlock <= firstBlock ||
      endBlock > source.doc.childCount
    )
      throw new RangeError('Expected a nonempty range of source blocks')

    const sourceFrom = blockOffsets[firstBlock]
    const sourceTo = blockOffsets[endBlock]
    const children: PmNode[] = []
    for (let i = firstBlock; i < endBlock; i++) children.push(source.doc.child(i))
    const doc = source.doc.copy(Fragment.fromArray(children))
    const mapping = new Mapping()
    if (sourceTo < source.doc.content.size)
      mapping.appendMap(new StepMap([sourceTo, source.doc.content.size - sourceTo, 0]))
    if (sourceFrom > 0) mapping.appendMap(new StepMap([0, sourceFrom, 0]))
    return { doc, sourceFrom, sourceTo, mapping }
  }

  return {
    /** State-dependent CSS and decoration positions in window coordinates.
     * Local typography depends only on the immutable children in this range.
     * Widget factories can read outside the range and are not reusable. */
    presentation(firstBlock: number, endBlock: number) {
      const { doc, sourceFrom, sourceTo, mapping } = range(firstBlock, endBlock)
      let hasWidget = false
      const facts = (set: DecorationSet | undefined) => {
        const spans = set?.find()
        if (!spans?.length) return
        return spans.map((span) => {
          if (span.from === span.to) hasWidget = true
          const local = span as Decoration & {
            inline: boolean
            type: { attrs?: Record<string, string> }
          }
          return { from: span.from, to: span.to, inline: local.inline, attrs: local.type.attrs }
        })
      }
      const providers = externalPresentation.flatMap(({ project, ...props }) => {
        const spans = facts(project?.(doc, sourceFrom, sourceTo, mapping))
        // A provider that has decorations elsewhere does not change this
        // range's presentation. Only effective props belong to its identity.
        return props.attributes || props.nodeViews || props.markViews || spans
          ? [{ ...props, spans }]
          : []
      })
      const rows = facts(projectRows?.(doc, sourceFrom, sourceTo, mapping))
      return hasWidget ? undefined : { providers, rows }
    },
    render(firstBlock: number, endBlock: number): MountedModelWindow {
      const { doc, sourceFrom, sourceTo, mapping } = range(firstBlock, endBlock)
      for (const prepare of prepareDecorations) prepare(doc, sourceFrom, sourceTo, mapping)
      // Start from the owner revision's row fills, then let the solver replace
      // them in the window's own state without dispatching to the owner.
      const rows = rowFillPlugin(projectRows?.(doc, sourceFrom, sourceTo, mapping))
      const state = EditorState.create({ doc, plugins: [...plugins, rows] })
      // These are distinct source ranges, never editor transactions. Replacing
      // a view's configuration and document together makes PM reset scrollTop,
      // forcing layout of the newly built table tree before typography is ready.
      view?.destroy()
      view = new EditorView(host, {
        state,
        editable: () => false,
        attributes: { inert: '', 'aria-hidden': 'true', spellcheck: 'false', tabindex: '-1' },
        dispatchTransaction(this: EditorView, tr) {
          if (!tr.docChanged && !tr.selectionSet && !tr.storedMarksSet)
            this.updateState(this.state.apply(tr))
        },
      })
      return { view, sourceFrom, sourceTo }
    },
    destroy() {
      view?.destroy()
      view = undefined
    },
  }
}
