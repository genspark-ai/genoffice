/**
 * Rich header/footer editing: a nested TipTap editor (textbox sub-editor
 * schema + tab stops) hosts the part's text paragraphs, so ribbon formatting
 * routes into it like a shape's text. PAGE / NUMPAGES / SECTIONPAGES field sentinels become
 * atom nodes showing the live number; layout-table rows and floating boxes
 * stay display-only and are spliced back around the edited paragraphs.
 */
import { Editor, Extension, Node, getSchema } from '@tiptap/core'
import { Plugin, TextSelection, type EditorState, type Transaction } from '@tiptap/pm/state'
import type { Node as ProseMirrorNode, ResolvedPos, Schema } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import {
  NEW_PICTURE_TOKEN_PREFIX,
  PAGE_MARK,
  SECTION_PAGES_MARK,
  TOTAL_PAGES_MARK,
  hfLineSlots,
  resolveCtxOf,
  unstatedParaSpacing,
  type HeaderFooter,
  type HfSource,
  type HfCellParaProps,
  type HfParagraph,
  type TabStop,
  type HfTableCell,
  type HfTableRow,
  type Run,
} from '@genoffice/docx-engine'
import { subEditorClosing } from '../commands/repeat'
import { dropActiveSubEditor, notifySubEditorState, setActiveSubEditor } from './active-editor'
import { pictureVectorOf } from './picture-vectors'
import { inlineToRuns, runsToInline, type PmNode } from './convert'
import { setDkBackground, setDkBackgroundImage, setDkBorder } from './dark-page'
import {
  TextboxParagraph,
  textboxSubExtensions,
  withoutSameNameAttributeParsing,
} from './extensions'
import { TWIPS_PER_PX } from './anchor-geometry'
import {
  hfFieldNumbersKey,
  liveHfFieldOf,
  type HfFieldKind,
  type HfFieldNumbers,
} from './hf-field-lock'
import { typedFieldCode } from './field-codes'
import {
  hfCellGeometry,
  hfParaPlaces,
  hfPictureLineSlots,
  hfRowStyle,
  makeGapHfEl,
  makeHfPictureLineEl,
  type HfPictureLine,
} from './hf-dom'
import { SpellMarksExtension, setSpellMarksActive } from './spell-marks'
import { keepIgnoredOnce, restoreIgnoredOnce } from './spell-menu'
import { keepStoryGrammar, restoreStoryGrammar } from './grammar-stories'
import { hfIsBlank, hfNewLike, hfParasOf } from './hf-text'

const FIELD_MARKS: Record<HfFieldKind, string> = {
  PAGE: PAGE_MARK,
  NUMPAGES: TOTAL_PAGES_MARK,
  SECTIONPAGES: SECTION_PAGES_MARK,
}

/** PAGE / NUMPAGES / SECTIONPAGES field: one atom per sentinel; the number is drawn from a decoration attribute */
const HfFieldNode = Node.create({
  name: 'hfField',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  marks: '_',
  addAttributes() {
    return { kind: { default: 'PAGE' as HfFieldKind } }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-hf-field]',
        getAttrs: (el) => ({ kind: (el as HTMLElement).getAttribute('data-hf-field') }),
      },
    ]
  },
  renderHTML({ node }) {
    return [
      'span',
      { class: 'hf-field', 'data-hf-field': node.attrs.kind as string, contenteditable: 'false' },
    ]
  },
})

/** live page / total numbers on the field atoms (set per mount through a transaction meta) */
const HfFieldNumbersExtension = Extension.create({
  name: 'hfFieldNumbers',
  addProseMirrorPlugins() {
    return [
      new Plugin<HfFieldNumbers>({
        key: hfFieldNumbersKey,
        state: {
          init: () => ({ page: '1', total: '1', section: '1' }),
          apply: (tr, prev) =>
            (tr.getMeta(hfFieldNumbersKey) as HfFieldNumbers | undefined) ?? prev,
        },
        props: {
          decorations(state) {
            const nums = hfFieldNumbersKey.getState(state)!
            const decos: Decoration[] = []
            state.doc.descendants((node, pos) => {
              if (node.type.name !== 'hfField') return
              const num =
                node.attrs.kind === 'NUMPAGES'
                  ? nums.total
                  : node.attrs.kind === 'SECTIONPAGES'
                    ? nums.section
                    : nums.page
              decos.push(Decoration.node(pos, pos + node.nodeSize, { 'data-hf-num': num }))
            })
            return DecorationSet.create(state.doc, decos)
          },
        },
      }),
    ]
  },
})

/** paragraph attrs carried both ways between HfParagraph and the editor node */
const HF_PARA_KEYS = [
  'styleId',
  'align',
  'lineSpacing',
  'lineRule',
  'lineRawTwips',
  'snapToGrid',
  'indentLeft',
  'indentRight',
  'indentFirstLine',
  'indentFirstLineChars',
  'spaceBefore',
  'spaceAfter',
  'spaceBeforeAuto',
  'spaceAfterAuto',
  'shadingFill',
  'shadingDisplay',
  'shadingClear',
  'borders',
  'bidi',
] as const

/**
 * Word sets a segment at a stop past the right margin (the built-in Header
 * style's right stop at 6.5" on a narrower column, probe 2026-11-20), as the
 * strip draws it: the editor line reaches out to its farthest stop instead of
 * the tab pinning the segment to the column edge. `tabStops` is the node's
 * JSON attribute; null when nothing reaches past the column.
 */
export function hfStopReachCss(tabStops: unknown, indentRight: unknown): string | null {
  if (typeof tabStops !== 'string' || indentRight) return null
  let stops: TabStop[]
  try {
    stops = JSON.parse(tabStops) as TabStop[]
  } catch {
    return null
  }
  const set = stops.filter((s) => s.val !== 'clear' && !s.rel).map((s) => s.pos)
  if (set.length === 0) return null
  const reach = Math.max(...set) / TWIPS_PER_PX
  return `margin-right:min(0px, calc(100% - ${reach.toFixed(1)}px))`
}

const HfParagraphNode = TextboxParagraph.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      bidi: { default: null as boolean | null },
      tabStops: { default: null as string | null },
      /** index of the source HfParagraph (its unmodeled fields survive the round trip) */
      hfIndex: { default: null as number | null, rendered: false },
      /** the spacing attrs are the resolved pPr, where a 0 is not stored: read from the
       *  part, or made in the editor (hfMadeSpacing). Without it the style rules space
       *  the paragraph (display only, never written back) */
      resolvedSpacing: { default: false, rendered: false },
    }
  },
  renderHTML(props) {
    const spec = this.parent?.(props) as [string, Record<string, string>, ...unknown[]]
    const attrs = spec[1]
    if (props.node.attrs.tabStops) attrs['data-tab-stops'] = String(props.node.attrs.tabStops)
    if (props.node.attrs.bidi) attrs.dir = 'rtl'
    const reach = hfStopReachCss(props.node.attrs.tabStops, props.node.attrs.indentRight)
    if (reach) attrs.style = attrs.style ? `${attrs.style};${reach}` : reach
    return spec
  },
})

/** layout-table row: flex columns of cells, each a stack of paragraphs. The
 *  geometry stays on the node (display only); isolating cells keep Backspace /
 *  Enter from merging text across cells, like ProseMirror tables. */
const HfRowNode = Node.create({
  name: 'hfRow',
  group: 'block',
  content: 'hfCell+',
  isolating: true,
  defining: true,
  addAttributes() {
    return {
      hfIndex: { default: null as number | null, rendered: false },
      row: { default: null as HfTableRow | null, rendered: false },
    }
  },
  parseHTML() {
    return [{ tag: 'div.page-hf-row' }]
  },
  renderHTML() {
    return ['div', { class: 'page-hf-para page-hf-row' }, 0]
  },
  addNodeView() {
    return ({ node }) => {
      const dom = document.createElement('div')
      dom.className = 'page-hf-para page-hf-row'
      Object.assign(dom.style, hfRowStyle((node.attrs.row as HfTableRow | null) ?? undefined))
      return { dom, contentDOM: dom }
    }
  },
})

/** caret at the first (side -1) or last (side 1) edge of a layout-table cell's text:
 *  no editor command joins across cells (isolating), so the keystroke must be
 *  swallowed before the browser's native deletion merges the cell elements */
export function atHfCellEdge(state: EditorState, side: -1 | 1, at?: ResolvedPos): boolean {
  if (!state.selection.empty && !at) return false
  const $from = at ?? state.selection.$from
  if (!$from.parent.isTextblock) return false
  const atEdge =
    side < 0 ? $from.parentOffset === 0 : $from.parentOffset === $from.parent.content.size
  if (!atEdge) return false
  for (let d = $from.depth - 1; d > 0; d--) {
    if ($from.node(d).type.name !== 'hfCell') continue
    const index = $from.index(d)
    return side < 0 ? index === 0 : index === $from.node(d).childCount - 1
  }
  return false
}

/** Home / End inside a layout-table cell, moved by the editor: Blink's own
 *  line-edge move after a DOM update in these cells reveals the caret by
 *  scrolling the document to its end */
function moveToCellLineEdge(view: EditorView, side: -1 | 1): boolean {
  const $from = domCaret(view) ?? view.state.selection.$from
  if (!$from.parent.isTextblock) return false
  let inCell = false
  for (let d = $from.depth - 1; d > 0; d--) inCell ||= $from.node(d).type.name === 'hfCell'
  if (!inCell) return false
  const start = $from.start()
  const end = $from.end()
  let pos = side < 0 ? start : end
  try {
    const caret = view.coordsAtPos($from.pos)
    const first = view.coordsAtPos(start)
    const last = view.coordsAtPos(end)
    const sameLine = (a: { top: number }, b: { top: number }) => Math.abs(a.top - b.top) < 2
    if (!sameLine(first, last)) {
      const para = view.domAtPos(start).node as HTMLElement
      const box = (para.nodeType === 1 ? para : para.parentElement!).getBoundingClientRect()
      const hit = view.posAtCoords({
        left: side < 0 ? box.left + 1 : box.right - 1,
        top: (caret.top + caret.bottom) / 2,
      })
      if (hit && hit.pos >= start && hit.pos <= end) pos = hit.pos
    }
  } catch {
    // no layout (tests): paragraph edge
  }
  view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)))
  return true
}

/** the caret as the browser has it: right after a caret-moving key the DOM
 *  selection can be ahead of the editor state's (synced on the next flush) */
function domCaret(view: EditorView): ResolvedPos | undefined {
  const sel = view.dom.ownerDocument.getSelection()
  if (!sel?.anchorNode || !sel.isCollapsed || !view.dom.contains(sel.anchorNode)) return undefined
  try {
    return view.state.doc.resolve(view.posAtDOM(sel.anchorNode, sel.anchorOffset))
  } catch {
    return undefined
  }
}

const HF_CELL_GEOM_KEYS = [
  'widthPct',
  'widthTwips',
  'fill',
  'borders',
  'vAlign',
  'marTwips',
  'align',
] as const

type HfCellGeom = Pick<HfTableCell, (typeof HF_CELL_GEOM_KEYS)[number]>

const HfCellNode = Node.create({
  name: 'hfCell',
  content: 'docParagraph+',
  isolating: true,
  defining: true,
  addAttributes() {
    return { cell: { default: null as HfCellGeom | null, rendered: false } }
  },
  parseHTML() {
    return [{ tag: 'div.page-hf-cell' }]
  },
  renderHTML() {
    return ['div', { class: 'page-hf-cell' }, 0]
  },
  addNodeView() {
    return ({ node }) => {
      const dom = document.createElement('div')
      dom.className = 'page-hf-cell'
      const cell = (node.attrs.cell as HfCellGeom | null) ?? {}
      const geom = hfCellGeometry({ paras: [], ...cell })
      Object.assign(dom.style, geom.style)
      if (cell.fill) setDkBackground(dom, `#${cell.fill}`)
      for (const [side, css] of Object.entries(geom.borders)) {
        setDkBorder(dom, side as 't' | 'b' | 'l' | 'r', css)
      }
      if (geom.diagonals) setDkBackgroundImage(dom, geom.diagonals)
      return { dom, contentDOM: dom }
    }
  },
})

export const hfSubExtensions = [
  ...textboxSubExtensions.filter((ext) => ext.name !== 'docParagraph'),
  ...[HfParagraphNode, HfRowNode, HfCellNode, HfFieldNode].map(withoutSameNameAttributeParsing),
  HfFieldNumbersExtension,
]

/** text-box content (saved as the box's bytes), a bound control's paragraphs (Word
 *  fills them from its store) and rows of nested tables stay display-only */
export function hfEditablePara(para: HfParagraph): boolean {
  if (para.box || para.boxAnchored || para.source?.box || para.source?.bound) return false
  return !para.cells?.some((cell) => cell.locked)
}

/** the editor stands for the paragraph: it holds it, or draws it between the ones it holds */
export function hfInEditor(para: HfParagraph): boolean {
  return hfEditablePara(para) || !(para.box || para.boxAnchored || para.cells)
}

/** cell paragraph props carried both ways between HfCellParaProps and the editor node */
const HF_CELL_PARA_KEYS = [
  'styleId',
  'align',
  'bidi',
  'indentLeft',
  'indentFirstLine',
  'spaceBefore',
  'spaceAfter',
  'lineRule',
  'lineRawTwips',
  'lineSpacing',
] as const

function fieldSplit(nodes: PmNode[]): PmNode[] {
  const out: PmNode[] = []
  for (const node of nodes) {
    if (node.type !== 'text' || !node.text) {
      out.push(node)
      continue
    }
    const marks = node.marks ? { marks: node.marks } : {}
    const re = new RegExp(`([${PAGE_MARK}${TOTAL_PAGES_MARK}${SECTION_PAGES_MARK}])`)
    for (const seg of node.text.split(re)) {
      const kind = (Object.keys(FIELD_MARKS) as HfFieldKind[]).find((k) => FIELD_MARKS[k] === seg)
      if (kind) out.push({ type: 'hfField', attrs: { kind }, ...marks })
      else if (seg) out.push({ type: 'text', text: seg, ...marks })
    }
  }
  return out
}

const openCodeOf = (node: PmNode | undefined) =>
  node?.type === 'text'
    ? node.marks?.find((m) => m.type === 'instrField' && m.attrs?.codeEdit === true)
    : undefined

/** a page code still between its braces is committed as the live field it spells */
function typedLiveField(nodes: PmNode[], i: number): HfFieldKind | null {
  const open = openCodeOf(nodes[i])
  const id = open?.attrs?.fieldId
  if (!open || [nodes[i - 1], nodes[i + 1]].some((n) => openCodeOf(n)?.attrs?.fieldId === id))
    return null
  return liveHfFieldOf(typedFieldCode(nodes[i].text ?? ''))
}

function fieldJoin(nodes: PmNode[]): PmNode[] {
  return nodes.map((node, i) => {
    const typed = typedLiveField(nodes, i)
    const kind = typed ?? (node.type === 'hfField' ? (node.attrs?.kind as HfFieldKind) : null)
    if (!kind) return node
    const marks = typed ? node.marks?.filter((m) => m.type !== 'instrField') : node.marks
    return {
      type: 'text',
      text: FIELD_MARKS[kind] ?? PAGE_MARK,
      ...(marks?.length ? { marks } : {}),
    }
  })
}

export type HfUnstatedSpacing = (
  styleId: string | null,
) => Pick<HfParagraph, 'spaceBefore' | 'spaceAfter'>

export function hfUnstatedSpacingOf(
  parsed: Parameters<typeof resolveCtxOf>[0] | null | undefined,
): HfUnstatedSpacing | undefined {
  if (!parsed) return undefined
  const ctx = resolveCtxOf(parsed)
  return (styleId) => unstatedParaSpacing(styleId, ctx)
}

/** a paragraph made in the editor (pasted, put in by a command) states no spacing: it is
 *  given what the saved file resolves for it, so editor, strip and reopened file agree */
function hfMadeSpacingTr(state: EditorState, spacingOf: HfUnstatedSpacing): Transaction | null {
  let tr: Transaction | null = null
  state.doc.forEach((node, pos) => {
    const { hfIndex, resolvedSpacing, styleId, spaceBefore, spaceAfter } = node.attrs
    if (node.type.name !== 'docParagraph' || hfIndex != null || resolvedSpacing) return
    const own = spacingOf((styleId as string | null) ?? null)
    tr ??= state.tr
    tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      spaceBefore: spaceBefore ?? own.spaceBefore ?? null,
      spaceAfter: spaceAfter ?? own.spaceAfter ?? null,
      resolvedSpacing: true,
    })
  })
  return tr
}

function hfMadeSpacing(spacingOf: HfUnstatedSpacing): Extension {
  return Extension.create({
    name: 'hfMadeSpacing',
    addProseMirrorPlugins() {
      return [
        new Plugin({
          appendTransaction: (trs, _old, state) =>
            trs.some((tr) => tr.docChanged) ? hfMadeSpacingTr(state, spacingOf) : null,
        }),
      ]
    },
  })
}

function cellParaNode(
  runs: Run[],
  props: HfCellParaProps | undefined,
  resolvedSpacing: boolean,
): PmNode {
  const attrs: Record<string, unknown> = { resolvedSpacing }
  for (const key of HF_CELL_PARA_KEYS) {
    const v = props?.[key]
    if (v !== undefined && v !== null) attrs[key] = v
  }
  if (props?.tabStops?.length) attrs.tabStops = JSON.stringify(props.tabStops)
  return { type: 'docParagraph', attrs, content: fieldSplit(runsToInline(runs)) }
}

function cellNode(cell: HfTableCell, read: boolean): PmNode {
  const geom: Record<string, unknown> = {}
  for (const key of HF_CELL_GEOM_KEYS) {
    if (cell[key] !== undefined) geom[key] = cell[key]
  }
  const paras = cell.paras.length > 0 ? cell.paras : [[]]
  return {
    type: 'hfCell',
    attrs: { cell: geom },
    content: paras.map((runs, k) =>
      cellParaNode(runs, cell.paraProps?.[k], read && cell.paras.length > 0),
    ),
  }
}

export function hfDocJson(value: HeaderFooter, unstatedSpacing?: HfUnstatedSpacing): PmNode {
  const paras = hfParasOf(value)
  const content: PmNode[] = []
  paras.forEach((para, i) => {
    if (!hfEditablePara(para)) return
    if (para.cells) {
      content.push({
        type: 'hfRow',
        attrs: { hfIndex: i, row: para.row ?? null },
        content: para.cells.map((cell) => cellNode(cell, !!para.source)),
      })
      return
    }
    // read from the part (HfParagraph.source), not made in this session
    const attrs: Record<string, unknown> = { hfIndex: i, resolvedSpacing: !!para.source }
    for (const key of HF_PARA_KEYS) {
      const v = (para as unknown as Record<string, unknown>)[key]
      if (v !== undefined && v !== null) attrs[key] = v
    }
    if (para.tabStops?.length) attrs.tabStops = JSON.stringify(para.tabStops)
    content.push({
      type: 'docParagraph',
      attrs,
      content: fieldSplit(runsToInline(para.runs)),
    })
  })
  // the editor's own line, made here: it opens with the spacing a made paragraph is given
  if (content.length === 0) {
    const made = unstatedSpacing && { ...unstatedSpacing(null), resolvedSpacing: true }
    content.push({ type: 'docParagraph', attrs: { hfIndex: null, ...made } })
  }
  return { type: 'doc', content }
}

let hfSchema: Schema | undefined
const hfStoryDocs = new WeakMap<object, ProseMirrorNode | null>()

/** a part's text as its editor holds it, read without opening one: positions are the editor's */
export function hfStoryDoc(value: HeaderFooter | null | undefined): ProseMirrorNode | null {
  if (!value) return null
  // a part read from the file is wrapped anew on every resolve; its paragraphs are the same list
  const key = value.paras?.length ? value.paras : value
  let doc = hfStoryDocs.get(key)
  if (doc === undefined) {
    try {
      hfSchema ??= getSchema(hfSubExtensions)
      doc = hfSchema.nodeFromJSON(hfDocJson(value))
    } catch {
      doc = null
    }
    hfStoryDocs.set(key, doc)
  }
  return doc
}

/** node JSON with the schema's null defaults and the display-only resolvedSpacing dropped,
 *  so an untouched cell compares equal */
function canonical(node: PmNode): unknown {
  const attrs = Object.fromEntries(
    Object.entries(node.attrs ?? {}).filter(
      ([k, v]) => v !== null && v !== undefined && k !== 'resolvedSpacing',
    ),
  )
  return {
    type: node.type,
    ...(Object.keys(attrs).length > 0 ? { attrs } : {}),
    ...(node.text !== undefined ? { text: node.text } : {}),
    ...(node.marks?.length ? { marks: node.marks } : {}),
    ...(node.content?.length ? { content: node.content.map(canonical) } : {}),
  }
}

/** `initial`: the same cell as the editor loaded it (schema-normalized), so
 *  an untouched cell compares equal despite attribute defaults */
function cellFromNode(node: PmNode, template: HfTableCell, initial?: PmNode): HfTableCell {
  const paraNodes = node.content ?? []
  const paras = paraNodes.map((p) => inlineToRuns(fieldJoin(p.content ?? [])))
  const paraProps = paraNodes.map((p, k): HfCellParaProps | undefined => {
    const props: Record<string, unknown> = { ...template.paraProps?.[k] }
    for (const key of HF_CELL_PARA_KEYS) {
      const v = p.attrs?.[key]
      if (v !== null && v !== undefined) props[key] = v
      else delete props[key]
    }
    if (typeof p.attrs?.tabStops === 'string') {
      try {
        const parsed: unknown = JSON.parse(p.attrs.tabStops)
        if (Array.isArray(parsed) && parsed.length > 0) props.tabStops = parsed
        else delete props.tabStops
      } catch {
        delete props.tabStops
      }
    } else delete props.tabStops
    return Object.keys(props).length > 0 ? (props as HfCellParaProps) : undefined
  })
  const changed =
    JSON.stringify(canonical(node)) !==
    JSON.stringify(canonical(initial ?? cellNode(template, true)))
  const propsOf = (props: HfCellParaProps | undefined) => JSON.stringify(props ?? {})
  const rewriteFormat = paraProps
    .map((props, k) => (propsOf(props) !== propsOf(template.paraProps?.[k]) ? k : -1))
    .filter((k) => k >= 0)
  return {
    ...template,
    paras,
    ...(paraProps.some(Boolean) ? { paraProps } : {}),
    ...(changed || template.rewrite ? { rewrite: true as const } : {}),
    ...(rewriteFormat.length > 0 || template.rewriteFormat
      ? {
          rewriteFormat: [...new Set([...(template.rewriteFormat ?? []), ...rewriteFormat])],
          priorParaProps: template.priorParaProps ?? template.paraProps ?? [],
        }
      : {}),
  }
}

function rowFromNode(node: PmNode, template: HfParagraph, initial?: PmNode): HfParagraph {
  const cells = (node.content ?? []).map((cellNodeJson, j) =>
    cellFromNode(cellNodeJson, template.cells?.[j] ?? { paras: [] }, initial?.content?.[j]),
  )
  return { ...template, runs: [], cells }
}

/** bytes of pictures inserted this session, keyed by the token their drawing carries */
function newPicturesOf(paras: HfParagraph[], prev?: HeaderFooter['newPictures']) {
  const out: NonNullable<HeaderFooter['newPictures']> = {}
  const runsOf = (p: HfParagraph) => [p.runs, ...(p.cells?.flatMap((c) => c.paras) ?? [])]
  for (const run of paras.flatMap(runsOf).flat()) {
    const xml = run.image?.xml ?? ''
    if (!xml.includes(NEW_PICTURE_TOKEN_PREFIX)) continue
    const token = new RegExp(`r:embed="(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)"`).exec(xml)?.[1]
    if (!token) continue
    const bytes = /^data:(image\/(?:png|jpeg|gif));base64,(.+)$/s.exec(run.image?.dataUrl ?? '')
    const svgBase64 = bytes ? pictureVectorOf(bytes[2]) : undefined
    if (bytes)
      out[token] = {
        base64: bytes[2],
        mime: bytes[1] as 'image/png',
        ...(svgBase64 ? { svgBase64 } : {}),
      }
    else if (prev?.[token]) out[token] = prev[token]
  }
  return Object.keys(out).length > 0 ? out : undefined
}

function paraFromNode(node: PmNode, template: HfParagraph): HfParagraph {
  const para: HfParagraph = {
    ...template,
    runs: inlineToRuns(fieldJoin(node.content ?? [])),
  }
  delete para.cells
  delete para.row
  delete para.box
  delete para.boxAnchored
  const attrs = node.attrs ?? {}
  for (const key of HF_PARA_KEYS) {
    const v = attrs[key]
    if (v !== null && v !== undefined) Object.assign(para, { [key]: v })
    else delete (para as unknown as Record<string, unknown>)[key]
  }
  if (typeof attrs.tabStops === 'string') {
    try {
      const parsed: unknown = JSON.parse(attrs.tabStops)
      if (Array.isArray(parsed) && parsed.length > 0) para.tabStops = parsed
      else delete para.tabStops
    } catch {
      delete para.tabStops
    }
  } else delete para.tabStops
  // a blank line takes its own mark size; the old value would size a line that no longer exists
  if (para.runs.length > 0) delete para.emptyRunSizeHalfPoints
  return para
}

/** a paragraph of the strip a doc commits: one the editor holds, or one it leaves as it was */
interface HfStripEntry {
  edited?: number
  kept?: number
  samePlace?: true
}

/** the paragraph of the part a node of the doc holds, was split off, or was moved away from */
interface HfNodeOwner {
  idx?: number
  half?: 'before' | 'after'
  moved?: true
}

/**
 * Enter leaves one hfIndex on both halves: the half with the content keeps the
 * paragraph (its place, field and drawing), the other was split off before or
 * after it. A half stays one while it stands next to its paragraph; moved away
 * it is a new line where it stands.
 */
function hfNodeOwners(nodes: readonly PmNode[], paras: readonly HfParagraph[]): HfNodeOwner[] {
  const groups = new Map<string, number[]>()
  const idxOf = (i: number) => nodes[i].attrs?.hfIndex as number
  nodes.forEach((node, i) => {
    const idx = node.attrs?.hfIndex
    if (typeof idx !== 'number' || !paras[idx] || !hfEditablePara(paras[idx])) return
    const key = paras[idx].cells ? `row ${idx}` : (paras[idx].source?.at ?? `new ${idx}`)
    groups.set(key, [...(groups.get(key) ?? []), i])
  })
  const out: HfNodeOwner[] = nodes.map(() => ({}))
  const holds = (i: number) => (nodes[i].content?.length ?? 0) > 0
  for (const at of groups.values()) {
    const whole = at.filter((i) => !paras[idxOf(i)].source?.half)
    const own = whole.length > 0 ? whole.filter((i) => idxOf(i) === idxOf(whole[0])) : at
    const para = paras[idxOf(own[0])]
    // the line of a drawing is the first: what is typed there stays in its paragraph
    const keeper = para.cells || para.lineOnly ? own[0] : (own.find(holds) ?? own[0])
    const member = new Set(at)
    const beside = (i: number) => {
      for (let k = Math.min(i, keeper) + 1; k < Math.max(i, keeper); k++)
        if (!member.has(k)) return false
      return true
    }
    for (const i of at) {
      const idx = idxOf(i)
      const half = i < keeper ? 'before' : 'after'
      if (i === keeper) out[i] = { idx }
      else if (para.cells) continue
      else if (!beside(i)) out[i] = { idx, moved: true }
      else if (idx !== idxOf(keeper) && paras[idx].source?.half === half) out[i] = { idx }
      else out[i] = { idx, half }
    }
  }
  return out
}

function hfHalfSource(para: HfParagraph, half: 'before' | 'after'): HfSource | undefined {
  const source = para.source
  if (!source || source.box || source.bound) return undefined
  return { at: source.at, half }
}

/** what the save goes by for a node: the place of its paragraph, or of the one it was split off */
function hfNodeSources(
  owners: readonly HfNodeOwner[],
  paras: readonly HfParagraph[],
): Array<Pick<HfParagraph, 'source' | 'cells'>> {
  return owners.map(({ idx, half, moved }) => {
    if (idx === undefined || moved) return {}
    const para = paras[idx]
    const source = half ? hfHalfSource(para, half) : para.source
    return { ...(source ? { source } : {}), ...(para.cells ? { cells: para.cells } : {}) }
  })
}

function hfStripCounted(nodes: readonly PmNode[], base: HeaderFooter): HfStripEntry[] {
  const paras = hfParasOf(base)
  const places = hfParaPlaces(paras)
  const seen = new Set<number>()
  const from = nodes.map((node) => {
    const idx = node.attrs?.hfIndex
    if (typeof idx !== 'number' || !paras[idx] || !hfEditablePara(paras[idx])) return undefined
    if (seen.has(idx)) return undefined
    seen.add(idx)
    return idx
  })
  const own = from.map((idx) => (idx === undefined ? undefined : places[idx]))
  const groups: Array<{ entries: HfStripEntry[]; from?: number }> = []
  let last = own.find((place) => place !== undefined)
  nodes.forEach((node, i) => {
    const place = own[i] ?? last
    // a row lives in its table: what is typed after it has a place of its own
    const joins = i > 0 && place === last && node.type !== 'hfRow' && nodes[i - 1].type !== 'hfRow'
    if (joins) {
      const group = groups[groups.length - 1]
      group.entries.push({ edited: i, samePlace: true })
      group.from ??= from[i]
    } else
      groups.push({ entries: [{ edited: i }], ...(from[i] !== undefined ? { from: from[i] } : {}) })
    last = place
  })
  const out: HfStripEntry[] = []
  let next = 0
  paras.forEach((para, i) => {
    if (!hfEditablePara(para)) {
      out.push({ kept: i })
      return
    }
    const at = groups.findIndex((group, k) => k >= next && group.from === i)
    if (at < 0) return
    for (const group of groups.slice(next, at + 1)) out.push(...group.entries)
    next = at + 1
  })
  for (const group of groups.slice(next)) out.push(...group.entries)
  return out
}

/**
 * The strip an editor's doc commits: its nodes in their order, and between
 * them the paragraphs the save keeps whatever the doc holds (display-only
 * ones, and the line of a drawing taken out of the doc), each where the save
 * leaves it (hfLineSlots), so the strip shows what is saved.
 */
function hfStripOf(nodes: readonly PmNode[], base: HeaderFooter): HfStripEntry[] {
  const paras = hfParasOf(base)
  const owners = hfNodeOwners(nodes, paras)
  const held = new Set(owners.map((owner) => owner.idx))
  const stays = (para: HfParagraph, i: number) =>
    !hfEditablePara(para) || (!held.has(i) && !!para.lineOnly && para.runs.length === 0)
  const fixed = paras.flatMap((para, i) => (stays(para, i) ? [i] : []))
  const firstText = paras.findIndex((p) => hfEditablePara(p) && !p.cells && !p.lineOnly)
  const slots = paras.some((para) => para.source)
    ? hfLineSlots(
        hfNodeSources(owners, paras),
        fixed.map((i) => ({
          at: paras[i].source?.at,
          ...(firstText < 0 || i < firstText ? { lead: true as const } : {}),
        })),
      )
    : null
  if (!slots) return hfStripCounted(nodes, base)
  const out: HfStripEntry[] = []
  for (let at = 0; at <= nodes.length; at++) {
    fixed.forEach((i, k) => {
      if (slots[k] === at) out.push({ kept: i })
    })
    if (at === nodes.length) break
    const own = owners[at].idx !== undefined && !owners[at].half && !owners[at].moved
    const joins =
      at > 0 &&
      !own &&
      out[out.length - 1]?.edited === at - 1 &&
      nodes[at].type !== 'hfRow' &&
      nodes[at - 1].type !== 'hfRow'
    out.push({ edited: at, ...(joins ? { samePlace: true as const } : {}) })
  }
  return out
}

/** editor doc → part paragraphs: rows/boxes go back to their original slots, like applyHfText */
export function hfValueFromDoc(doc: PmNode, base: HeaderFooter, initial?: PmNode): HeaderFooter {
  const paras = hfParasOf(base)
  const loaded = new Map<unknown, PmNode>()
  for (const node of initial?.content ?? []) loaded.set(node.attrs?.hfIndex, node)
  const initialRow = (hfIndex: unknown) =>
    initial?.content?.find((n) => n.type === 'hfRow' && n.attrs?.hfIndex === hfIndex)
  const editable = paras.filter(hfEditablePara)
  const fallback = hfNewLike(editable[editable.length - 1] ?? { align: 'center', runs: [] })
  const nodes = doc.content ?? []
  const owners = hfNodeOwners(nodes, paras)
  const edited: HfParagraph[] = nodes.map((node, i) => {
    const { idx, half, moved } = owners[i]
    const source = idx === undefined ? null : paras[idx]
    if (node.type === 'hfRow')
      return rowFromNode(node, source?.cells ? source : { runs: [] }, initialRow(idx))
    if (!source || source.cells) return paraFromNode(node, fallback)
    if (moved) return paraFromNode(node, hfNewLike(source))
    if (half) {
      const beside = hfHalfSource(source, half)
      return paraFromNode(node, { ...hfNewLike(source), ...(beside ? { source: beside } : {}) })
    }
    // a paragraph the user left as it was loaded stays the part's own: its bytes are kept
    const was = loaded.get(idx)
    if (was && JSON.stringify(canonical(was)) === JSON.stringify(canonical(node))) return source
    return paraFromNode(node, source)
  })
  const next = hfStripOf(nodes, base).map((entry): HfParagraph => {
    if (entry.edited === undefined) return paras[entry.kept!]
    const { samePlace: _was, ...para } = edited[entry.edited]
    return entry.samePlace ? { ...para, samePlace: true } : para
  })
  const text = edited
    .filter((p) => !p.cells)
    .map((p) => p.runs.map((r: Run) => r.text).join(''))
    .join('')
  // fields are atoms here, so the flag follows the marks: a removed field must not
  // come back as the save path's appended page-number paragraph
  const allRuns = (p: HfParagraph) => [
    ...p.runs,
    ...(p.cells?.flatMap((c) => c.paras.flat()) ?? []),
  ]
  const pageNumber = next.some((p) => allRuns(p).some((r) => r.text.includes(PAGE_MARK)))
  const newPictures = newPicturesOf(next, base.newPictures)
  // a typed edit regenerates the part: the resolved-bytes shortcut no longer applies
  const { newPictures: _prev, keepContent: _keep, ...rest } = base
  return {
    ...rest,
    text,
    paras: next,
    pageNumber,
    ...(newPictures ? { newPictures } : {}),
    ...(paras.some((p) => p.source) ? { sourcePlaces: true as const } : {}),
  }
}

/**
 * The place (hfParaPlaces) of each paragraph the editor holds in the strip its
 * doc commits (hfValueFromDoc).
 */
export function hfDocPlaces(nodes: readonly PmNode[], base: HeaderFooter): number[] {
  const strip = hfStripOf(nodes, base)
  const places = hfParaPlaces(strip)
  const out: number[] = []
  strip.forEach((entry, i) => {
    if (entry.edited !== undefined) out[entry.edited] = places[i]
  })
  return out
}

export interface HfBetween {
  pos: number
  line?: number
  para?: number
}

/**
 * The picture lines and the kept paragraphs of a strip in its editor: each
 * before the first node that follows it in the strip the doc commits (at the
 * end for what follows them all), so they stand where the save leaves them.
 */
export function hfBetweenOf(
  doc: ProseMirrorNode,
  base: HeaderFooter,
  lines: readonly HfPictureLine[],
): HfBetween[] {
  const nodes = (doc.toJSON() as PmNode).content ?? []
  const starts: number[] = []
  doc.forEach((_node, offset) => starts.push(offset))
  const paras = hfParasOf(base)
  const strip = hfStripOf(nodes, base)
  const sources = hfNodeSources(hfNodeOwners(nodes, paras), paras)
  const slots = hfPictureLineSlots(
    strip.map((entry) =>
      entry.edited === undefined
        ? paras[entry.kept!]
        : { ...sources[entry.edited], ...(entry.samePlace ? { samePlace: true as const } : {}) },
    ),
    lines,
  )
  const out: HfBetween[] = []
  const posFrom = (at: number) => {
    const next = strip.slice(at).find((entry) => entry.edited !== undefined)
    return next ? starts[next.edited!] : doc.content.size
  }
  for (let at = 0; at <= strip.length; at++) {
    slots.forEach((slot, k) => {
      if (slot === at) out.push({ pos: posFrom(at), line: k })
    })
    const kept = strip[at]?.kept
    if (kept !== undefined && hfInEditor(paras[kept])) out.push({ pos: posFrom(at), para: kept })
  }
  return out
}

export function hfPictureLinePositions(
  doc: ProseMirrorNode,
  base: HeaderFooter,
  lines: readonly HfPictureLine[],
): number[] {
  const out: number[] = []
  for (const item of hfBetweenOf(doc, base, lines))
    if (item.line !== undefined) out[item.line] = item.pos
  return out
}

function hfBetweenExtension(
  lines: readonly HfPictureLine[],
  base: HeaderFooter,
  paraEl: (index: number) => HTMLElement,
) {
  // one element a line for as long as the editor lives: what is selected on it stays selected
  const lineEls = lines.map((line) =>
    makeHfPictureLineEl(line.images, {
      top: (line.spaceBefore ?? 0) / TWIPS_PER_PX,
      bottom: (line.spaceAfter ?? 0) / TWIPS_PER_PX,
    }),
  )
  const paraEls = new Map<number, HTMLElement>()
  const elOf = (index: number) => {
    if (!paraEls.has(index)) paraEls.set(index, paraEl(index))
    return paraEls.get(index)!
  }
  return Extension.create({
    name: 'hfPictureLines',
    addProseMirrorPlugins() {
      return [
        new Plugin({
          props: {
            decorations(state) {
              const items = hfBetweenOf(state.doc, base, lines)
              return DecorationSet.create(
                state.doc,
                items.map((item, rank) =>
                  // what stands at one position keeps the order of the part
                  Decoration.widget(
                    item.pos,
                    item.line !== undefined ? lineEls[item.line] : elOf(item.para!),
                    {
                      side: rank - items.length,
                      key:
                        item.line !== undefined
                          ? `hf-picture-line-${item.line}`
                          : `hf-kept-para-${item.para}`,
                    },
                  ),
                ),
              )
            },
          },
        }),
      ]
    },
  })
}

/** Picture from File: an inline picture at the caret, fitted to the cell or strip width */
export function insertHfPicture(
  editor: Editor,
  picture: { dataUrl: string; widthPx: number; heightPx: number },
): void {
  const { $from } = editor.state.selection
  let hostWidth = editor.view.dom.clientWidth
  for (let d = $from.depth; d > 0; d--) {
    if ($from.node(d).type.name !== 'hfCell') continue
    const dom = editor.view.nodeDOM($from.before(d)) as HTMLElement | null
    if (dom) {
      const cs = getComputedStyle(dom)
      hostWidth = dom.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight)
    }
    break
  }
  const scale = hostWidth > 0 ? Math.min(1, hostWidth / picture.widthPx) : 1
  // the strip is already on screen; the default focus scroll jumps the page
  editor
    .chain()
    .focus(undefined, { scrollIntoView: false })
    .insertContent({
      type: 'docInlineImage',
      attrs: {
        dataUrl: picture.dataUrl,
        widthPx: Math.max(1, Math.round(picture.widthPx * scale)),
        heightPx: Math.max(1, Math.round(picture.heightPx * scale)),
      },
    })
    .run()
}

export function insertHfField(editor: Editor, kind: HfFieldKind): void {
  editor.chain().focus().insertContent({ type: 'hfField', attrs: { kind } }).run()
}

/** DATE / TIME / FILENAME: cached result text under the instrField mark, like the body */
export function insertHfInstrField(editor: Editor, instr: string, value: string): void {
  editor
    .chain()
    .focus()
    .insertContent({
      type: 'text',
      text: value || ' ',
      marks: [{ type: 'instrField', attrs: { instr } }],
    })
    .unsetMark('instrField')
    .run()
}

export const HF_COMMIT_EVENT = 'ai-docs-commit-tables'

let openStrips = 0
/** whether a header or footer is being edited: what it holds reaches the app only at a pause */
export const hfEditorOpen = (): boolean => openStrips > 0

/** pause in typing after which an open strip commits what it holds (a re-pagination per pause) */
export const HF_LIVE_COMMIT_MS = 250

/** focus moving here keeps the header editor open (ribbon formatting acts on it, Word-style) */
const KEEP_OPEN_SELECTOR =
  '.ribbon, [data-rb-panel], .modal, .modal-backdrop, .ctx-menu, .picture-format-pane'

export interface HfEditorHandle {
  editor: Editor
  /** current content when it differs from the mounted value, or from the last commit */
  changed(): HeaderFooter | null
  /** commit (when changed), destroy the editor and report the exit */
  exit(): void
  /** destroy the editor without committing (the strip's ownership changed underneath it) */
  discard(): void
}

export function mountHfEditor(
  host: HTMLElement,
  opts: {
    value: HeaderFooter
    pageNo: string
    pageTotal: string
    /** the edited page's section page count (SECTIONPAGES); defaults to pageTotal */
    sectionPages?: string
    spellcheck: boolean
    /** the part being edited: its Ignore Once words outlive the editor under this name */
    storyKey?: string
    /** the paragraph a blank part starts with (Word: the Header / Footer style, hfBlankPara) */
    blank?: HfParagraph
    /** what a paragraph that states no spacing resolves to in this document */
    unstatedSpacing?: HfUnstatedSpacing
    /** the strip's pictures on lines of their own (hfPictureLines): drawn between
     *  the paragraphs where each line stands, as the strip shows them when closed */
    pictureLines?: readonly HfPictureLine[]
    onCommit: (next: HeaderFooter) => void
    onExit: () => void
  },
): HfEditorHandle {
  const value =
    opts.blank && hfIsBlank(opts.value) ? { ...opts.value, paras: [opts.blank] } : opts.value
  let scheduleLive = () => {}
  const editor: Editor = new Editor({
    element: host,
    extensions: [
      ...hfSubExtensions,
      SpellMarksExtension,
      ...(opts.unstatedSpacing ? [hfMadeSpacing(opts.unstatedSpacing)] : []),
      hfBetweenExtension(opts.pictureLines ?? [], value, (index) => {
        const strip = makeGapHfEl({
          kind: 'header',
          value: { text: '', paras: [hfParasOf(value)[index]] },
          pageNo: opts.pageNo,
          pageTotal: Number(opts.pageTotal) || 1,
          sectionPages: Number(opts.sectionPages ?? opts.pageTotal) || 1,
        })
        const el = strip.querySelector<HTMLElement>('.page-hf-para') ?? strip
        el.contentEditable = 'false'
        return el
      }),
    ],
    content: hfDocJson(value, opts.unstatedSpacing),
    editorProps: {
      // the red lines are the page's own here too, not the browser's
      attributes: { class: 'page-hf-editor', spellcheck: 'false' },
      handleKeyDown: (view, event) => {
        if (
          (event.key === 'End' || event.key === 'Home') &&
          !event.shiftKey &&
          !event.altKey &&
          !event.ctrlKey &&
          !event.metaKey
        ) {
          if (!moveToCellLineEdge(view, event.key === 'End' ? 1 : -1)) return false
          event.preventDefault()
          return true
        }
        if (event.key === 'Backspace' || event.key === 'Delete') {
          if (!atHfCellEdge(view.state, event.key === 'Backspace' ? -1 : 1, domCaret(view)))
            return false
          event.preventDefault()
          return true
        }
        if (event.key !== 'Escape') return false
        event.preventDefault()
        queueMicrotask(exit)
        return true
      },
    },
    onFocus: () => setActiveSubEditor(editor),
    onTransaction: ({ transaction }) => {
      notifySubEditorState(transaction.docChanged)
      if (transaction.docChanged) scheduleLive()
    },
  })
  if (opts.storyKey) {
    restoreIgnoredOnce(opts.storyKey, editor)
    restoreStoryGrammar(opts.storyKey, editor)
  }
  setSpellMarksActive(editor, opts.spellcheck)
  editor.view.dispatch(
    editor.state.tr.setMeta(hfFieldNumbersKey, {
      page: opts.pageNo,
      total: opts.pageTotal,
      section: opts.sectionPages ?? opts.pageTotal,
    }),
  )
  // compared after schema normalization, so untouched null attrs never read as an edit
  const initialDoc = editor.getJSON() as PmNode
  const initialSig = JSON.stringify(initialDoc)
  // moves on with each commit: going back to the initial text after one is a change, too
  let committedSig = initialSig

  const changed = (): HeaderFooter | null => {
    const doc = editor.getJSON() as PmNode
    return JSON.stringify(doc) === committedSig ? null : hfValueFromDoc(doc, value, initialDoc)
  }
  let exited = false
  // Word lays the page out again as the part grows: a pause in typing commits
  // what is there, so the body moves below a taller header while it is open
  let liveTimer: ReturnType<typeof setTimeout> | null = null
  const commitLive = () => {
    liveTimer = null
    if (exited) return
    const next = changed()
    if (!next) return
    committedSig = JSON.stringify(editor.getJSON())
    opts.onCommit(next)
  }
  scheduleLive = () => {
    if (liveTimer) clearTimeout(liveTimer)
    liveTimer = setTimeout(commitLive, HF_LIVE_COMMIT_MS)
  }
  const onCommitEvent = () => {
    const next = changed()
    if (next) opts.onCommit(next)
    exit()
  }
  const onFocusOut = (e: FocusEvent) => {
    const next = e.relatedTarget as HTMLElement | null
    if (next && (host.contains(next) || next.closest(KEEP_OPEN_SELECTOR))) return
    if (next) return exit()
    // no relatedTarget: either a real blur or Blink blurring the strip a
    // re-pagination is about to detach (dispatched synchronously, host still
    // connected). Decide once the removal has run: a detached host is re-hosted
    // or exited by its owner
    queueMicrotask(() => {
      if (exited || !host.isConnected) return
      if (document.activeElement && host.contains(document.activeElement)) return
      exit()
    })
  }
  const close = (commit: boolean) => {
    if (exited) return
    exited = true
    openStrips -= 1
    if (liveTimer) clearTimeout(liveTimer)
    host.removeEventListener('focusout', onFocusOut)
    window.removeEventListener(HF_COMMIT_EVENT, onCommitEvent)
    const edited = JSON.stringify(editor.getJSON()) !== initialSig
    const next = commit ? changed() : null
    // a discarded strip still counts: its owner drained or replaced what it held
    if (opts.storyKey) {
      keepIgnoredOnce(opts.storyKey, editor.state)
      keepStoryGrammar(opts.storyKey, editor.state)
    }
    subEditorClosing(editor, edited)
    dropActiveSubEditor(editor)
    editor.destroy()
    if (next) opts.onCommit(next)
    opts.onExit()
  }
  const exit = () => close(true)
  host.addEventListener('focusout', onFocusOut)
  window.addEventListener(HF_COMMIT_EVENT, onCommitEvent)
  openStrips += 1
  editor.commands.focus('end')
  return { editor, changed, exit, discard: () => close(false) }
}

export { liveHfFieldOf, type HfFieldKind }
