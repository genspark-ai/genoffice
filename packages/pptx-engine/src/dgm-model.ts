/**
 * The content of a diagram's parts, with no package plumbing: the semantic data
 * model (written and read back), this app's own layout definitions in the
 * diagram layout language, a quick style and a colour transform that use theme
 * colours, and the drawing this app caches beside them.
 *
 * PowerPoint lays a diagram out again from the data and layout parts whenever
 * it opens one, and writes the presentation points itself; the cached drawing
 * is for readers that do not.
 */
import { DGM_NS, DSP_NS } from './dgm-parts'
import type { SmartArtItem, SmartArtNode } from './smartart-layout'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

const OWN = 'urn:genoffice/officeart'
export const DGM_QUICK_STYLE_ID = `${OWN}/quickstyle/simple`
export const DGM_COLORS_ID = `${OWN}/colors/accent1`

/** The layouts this app writes as real diagrams */
export type DgmLayoutKey =
  | 'basicProcess'
  | 'verticalBulletList'
  | 'basicCycle'
  | 'basicMatrix'
  | 'basicVenn'
  | 'basicPyramid'
  | 'verticalBlockList'
  | 'horizontalBulletList'
  | 'chevronList'
  | 'verticalChevronList'
  | 'continuousBlockProcess'
  | 'pyramidList'
  | 'basicTimeline'
  | 'targetList'
  | 'basicTarget'
  | 'hierarchyList'
  | 'organizationChart'
  | 'radialList'
  | 'verticalPictureAccentList'
  | 'continuousPictureList'
  | 'bendingPictureAccentList'

interface DgmLayoutSpec {
  id: string
  category: string
  title: string
  desc: string
}

const LAYOUTS: Record<DgmLayoutKey, DgmLayoutSpec> = {
  basicProcess: {
    id: `${OWN}/layout/basicProcess`,
    category: 'process',
    title: 'Basic Process',
    desc: 'Steps in a row, each followed by an arrow to the next.',
  },
  verticalBulletList: {
    id: `${OWN}/layout/verticalBulletList`,
    category: 'list',
    title: 'Vertical Bullet List',
    desc: 'Items one under another, each as wide as the frame, with what is under an item listed below it.',
  },
  basicCycle: {
    id: `${OWN}/layout/basicCycle`,
    category: 'cycle',
    title: 'Basic Cycle',
    desc: 'Items around a circle, each followed by an arrow to the next.',
  },
  basicMatrix: {
    id: `${OWN}/layout/basicMatrix`,
    category: 'matrix',
    title: 'Basic Matrix',
    desc: 'The first four items in the quarters of a square.',
  },
  basicVenn: {
    id: `${OWN}/layout/basicVenn`,
    category: 'relationship',
    title: 'Basic Venn',
    desc: 'Up to seven items as circles that overlap their neighbours.',
  },
  basicPyramid: {
    id: `${OWN}/layout/basicPyramid`,
    category: 'pyramid',
    title: 'Basic Pyramid',
    desc: 'Items as the levels of a pyramid, the first at the top.',
  },
  verticalBlockList: {
    id: `${OWN}/layout/verticalBlockList`,
    category: 'list',
    title: 'Vertical Block List',
    desc: 'Items as blocks one under another, with what is under an item listed beside its block.',
  },
  horizontalBulletList: {
    id: `${OWN}/layout/horizontalBulletList`,
    category: 'list',
    title: 'Horizontal Bullet List',
    desc: 'Items as headings side by side, with what is under an item listed below its heading.',
  },
  chevronList: {
    id: `${OWN}/layout/chevronList`,
    category: 'process',
    title: 'Chevron List',
    desc: 'Items as chevrons one under another, each followed in its row by a chevron for every item under it.',
  },
  verticalChevronList: {
    id: `${OWN}/layout/verticalChevronList`,
    category: 'process',
    title: 'Vertical Chevron List',
    desc: 'Items as chevrons that point down, with what is under an item listed beside its chevron.',
  },
  continuousBlockProcess: {
    id: `${OWN}/layout/continuousBlockProcess`,
    category: 'process',
    title: 'Continuous Block Process',
    desc: 'Items as blocks in a row on one arrow.',
  },
  pyramidList: {
    id: `${OWN}/layout/pyramidList`,
    category: 'pyramid',
    title: 'Pyramid List',
    desc: 'Items as boxes one under another on a triangle.',
  },
  basicTimeline: {
    id: `${OWN}/layout/basicTimeline`,
    category: 'process',
    title: 'Basic Timeline',
    desc: 'Items as points along an arrow, named above and below it in turn.',
  },
  targetList: {
    id: `${OWN}/layout/targetList`,
    category: 'list',
    title: 'Target List',
    desc: 'Up to seven items, each a band of a target with its text beside it.',
  },
  basicTarget: {
    id: `${OWN}/layout/basicTarget`,
    category: 'relationship',
    title: 'Basic Target',
    desc: 'Up to seven items as the rings of a target, the first in the middle, each named beside it.',
  },
  hierarchyList: {
    id: `${OWN}/layout/hierarchyList`,
    category: 'hierarchy',
    title: 'Hierarchy List',
    desc: 'Items side by side, each over a list of the items under it.',
  },
  organizationChart: {
    id: `${OWN}/layout/organizationChart`,
    category: 'hierarchy',
    title: 'Organization Chart',
    desc: 'Items as boxes, each over a row of the items under it and joined to them.',
  },
  radialList: {
    id: `${OWN}/layout/radialList`,
    category: 'relationship',
    title: 'Radial List',
    desc: 'Up to five items as circles on an arc, each joined to one round picture they share.',
  },
  verticalPictureAccentList: {
    id: `${OWN}/layout/verticalPictureAccentList`,
    category: 'list',
    title: 'Vertical Picture Accent List',
    desc: 'Items one under another, each a bar that points at a round picture.',
  },
  continuousPictureList: {
    id: `${OWN}/layout/continuousPictureList`,
    category: 'list',
    title: 'Continuous Picture List',
    desc: 'Items as columns side by side, each under a round picture, over one arrow that points both ways.',
  },
  bendingPictureAccentList: {
    id: `${OWN}/layout/bendingPictureAccentList`,
    category: 'list',
    title: 'Bending Picture Accent List',
    desc: 'Items as tiles in rows, each a box over its title with a round picture at its corner.',
  },
}

/** The label a layout's nodes take their look from: what a format pick is laid on */
export const dgmNodeLabel = (key: DgmLayoutKey): DgmStyleLabel =>
  key === 'basicVenn'
    ? 'vennNode1'
    : key === 'horizontalBulletList' ||
        key === 'verticalChevronList' ||
        key === 'bendingPictureAccentList'
      ? 'alignNode1'
      : key === 'pyramidList'
        ? 'fgAcc1'
        : 'node1'

export const dgmLayoutSpec = (key: DgmLayoutKey): DgmLayoutSpec => LAYOUTS[key]

export const dgmLayoutId = (key: DgmLayoutKey): string => LAYOUTS[key].id

/**
 * 1 is the definition first written, which did not hold a step to a height (PowerPoint
 * drew it as tall as the frame); 2 states it on the step itself. A file keeps the
 * version it has until its diagram is next edited.
 */
export type DgmLayoutVersion = 1 | 2
export const DGM_LAYOUT_VERSION: DgmLayoutVersion = 2

/** The version of one of this app's definitions, told from what it says of a step's height */
export function ownDgmLayoutVersion(layoutXml: string): DgmLayoutVersion {
  const own = ownDgmLayout(layoutXml)
  if (own && own !== 'basicProcess') return DGM_LAYOUT_VERSION
  const step = /<dgm:layoutNode\b[^>]*\bname="step"[\s\S]*?<\/dgm:layoutNode>/.exec(layoutXml)?.[0]
  return step && /<dgm:constr\b[^>]*\btype="h"/.test(step) ? 2 : 1
}

/** The id a layout, quick style or colours part states for itself */
export const dgmPartId = (partXml: string | null | undefined): string | undefined =>
  partXml ? /\buniqueId="([^"]+)"/.exec(partXml)?.[1] : undefined

/**
 * A definition's id without the number PowerPoint adds on save (`basicProcess#3`) when it
 * already holds another definition under that id. The part and the points that name it keep
 * the id as the file has it.
 */
export const dgmBaseId = (id: string): string => id.replace(/#\d+$/, '')

/** Which of this app's layouts a layout part is, by its uniqueId; null for any other definition. */
export function ownDgmLayout(layoutXml: string | undefined): DgmLayoutKey | null {
  const id = dgmPartId(layoutXml)
  if (!id) return null
  const base = dgmBaseId(id)
  return (Object.keys(LAYOUTS) as DgmLayoutKey[]).find((k) => LAYOUTS[k].id === base) ?? null
}

const newModelId = (): string => `{${globalThis.crypto.randomUUID().toUpperCase()}}`

const toNode = (item: SmartArtItem): SmartArtNode =>
  typeof item === 'string' ? { text: item } : item

const EMPTY_TEXT = '<dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t>'

/** The properties of a node's runs as the data part holds them, without the size the layout gives */
export interface DgmRunProps {
  attrs: string
  inner: string
}
const NO_RUN_PROPS: DgmRunProps = { attrs: '', inner: '' }

const rPrXml = (p: DgmRunProps, extraAttrs = ''): string =>
  p.inner ? `<a:rPr${p.attrs}${extraAttrs}>${p.inner}</a:rPr>` : `<a:rPr${p.attrs}${extraAttrs}/>`

/**
 * An item's text as its paragraphs, each the pieces a soft break parts. A line feed is the
 * end of a paragraph, unless `soft` names it by its place among the text's line feeds.
 */
export function textParagraphs(text: string, soft: readonly number[] = []): string[][] {
  const out: string[][] = [[]]
  text.split('\n').forEach((piece, k) => {
    if (k > 0 && !soft.includes(k - 1)) out.push([])
    out[out.length - 1]!.push(piece)
  })
  return out
}

/** The soft breaks an item keeps under other text: those it had, while it has as many lines */
export const keptSoftBreaks = (
  was: Pick<DgmDataNode, 'text' | 'softBreaks'> | undefined,
  text: string,
): readonly number[] | undefined =>
  was?.softBreaks && was.text.split('\n').length === text.split('\n').length
    ? was.softBreaks
    : undefined

export function nodeTextXml(
  text: string,
  props: DgmRunProps = NO_RUN_PROPS,
  soft?: readonly number[],
): string {
  const paragraphs = textParagraphs(text, soft)
  const body = paragraphs
    .map((pieces) => {
      const runs = pieces
        .map((line) => (line ? `<a:r>${rPrXml(props)}<a:t>${escapeXmlText(line)}</a:t></a:r>` : ''))
        .join('<a:br/>')
      // an empty paragraph among others is written as PowerPoint writes one
      return `<a:p>${runs || (paragraphs.length > 1 ? '<a:endParaRPr/>' : '')}</a:p>`
    })
    .join('')
  return `<dgm:t><a:bodyPr/><a:lstStyle/>${body}</dgm:t>`
}

export interface DgmDataOptions {
  layout: DgmLayoutKey
  /** the slide relationship of the cached drawing, named in the model's extension */
  drawingRelId?: string
  /** model ids, for a deterministic part in tests */
  newId?: () => string
  /** the ids the diagram's other parts state, where they are not this app's own as written */
  ids?: { layout?: string; quickStyle?: string; colors?: string }
}

/** The semantic data model; presentation points are left to the application that lays it out */
export function buildDgmDataXml(items: readonly SmartArtItem[], opts: DgmDataOptions): string {
  const id = opts.newId ?? newModelId
  const spec = LAYOUTS[opts.layout]
  const docId = id()
  const pts: string[] = [
    `<dgm:pt modelId="${docId}" type="doc"><dgm:prSet loTypeId="${escapeXmlAttr(opts.ids?.layout ?? spec.id)}" loCatId="${spec.category}" ` +
      `qsTypeId="${escapeXmlAttr(opts.ids?.quickStyle ?? DGM_QUICK_STYLE_ID)}" qsCatId="simple" ` +
      `csTypeId="${escapeXmlAttr(opts.ids?.colors ?? DGM_COLORS_ID)}" csCatId="accent1"/>` +
      `<dgm:spPr/>${EMPTY_TEXT}</dgm:pt>`,
  ]
  const cxns: string[] = []
  const add = (parentId: string, nodes: readonly SmartArtItem[]): void => {
    nodes.map(toNode).forEach((node, order) => {
      const nodeId = id()
      const cxnId = id()
      const parTrans = id()
      const sibTrans = id()
      pts.push(
        `<dgm:pt modelId="${nodeId}"><dgm:prSet/><dgm:spPr/>${nodeTextXml(node.text)}</dgm:pt>`,
        `<dgm:pt modelId="${parTrans}" type="parTrans" cxnId="${cxnId}"><dgm:prSet/><dgm:spPr/>${EMPTY_TEXT}</dgm:pt>`,
        `<dgm:pt modelId="${sibTrans}" type="sibTrans" cxnId="${cxnId}"><dgm:prSet/><dgm:spPr/>${EMPTY_TEXT}</dgm:pt>`,
      )
      cxns.push(
        `<dgm:cxn modelId="${cxnId}" srcId="${parentId}" destId="${nodeId}" srcOrd="${order}" destOrd="0" ` +
          `parTransId="${parTrans}" sibTransId="${sibTrans}"/>`,
      )
      if (node.children?.length) add(nodeId, node.children)
    })
  }
  add(docId, items)
  const ext = opts.drawingRelId
    ? `<dgm:extLst><a:ext uri="${DSP_NS}"><dsp:dataModelExt xmlns:dsp="${DSP_NS}" ` +
      `relId="${escapeXmlAttr(opts.drawingRelId)}" minVer="${DGM_NS}"/></a:ext></dgm:extLst>`
    : ''
  return (
    `${XML_DECL}<dgm:dataModel xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}">` +
    `<dgm:ptLst>${pts.join('')}</dgm:ptLst><dgm:cxnLst>${cxns.join('')}</dgm:cxnLst>` +
    `<dgm:bg/><dgm:whole/>${ext}</dgm:dataModel>`
  )
}

const unescapeXml = (s: string): string =>
  s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_m, n: string) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, n: string) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/&amp;/g, '&')

const attrOf = (attrs: string, name: string): string | undefined =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(attrs)?.[1]

const POINT_PARAGRAPH = /<a:p\b[^>]*>[\s\S]*?<\/a:p>|<a:p\b[^>]*\/>/g
const POINT_PIECE = /<a:t\b[^>]*>([^<]*)<\/a:t>|<a:br\b[^>]*?\/?>/g

/** A point's text: a line feed between its paragraphs and for each break inside one */
function pointText(body: string): string {
  return (body.match(POINT_PARAGRAPH) ?? [])
    .map((p) =>
      [...p.matchAll(POINT_PIECE)]
        .map((m) => (m[0].startsWith('<a:br') ? '\n' : unescapeXml(m[1] ?? '')))
        .join(''),
    )
    .join('\n')
}

/** Which of the line feeds of a point's text are breaks inside a paragraph, by their place */
function pointSoftBreaks(body: string): number[] {
  const out: number[] = []
  let at = 0
  for (const p of body.match(POINT_PARAGRAPH) ?? []) {
    for (const m of p.matchAll(POINT_PIECE)) if (m[0].startsWith('<a:br')) out.push(at++)
    at++
  }
  return out
}

/** Standard, Both, Left Hanging, Right Hanging: `dgm:hierBranch` without a value, or with this one */
export type DgmHierBranch = 'std' | 'hang' | 'l' | 'r'

/** A node of the data model as the tree reads it */
export interface DgmDataNode extends SmartArtNode {
  modelId: string
  /** the connection that hangs this node under its parent */
  cxnId?: string
  /** the sibling transition after this node, when the model names one */
  sibTransId?: string
  /** what its first run says of its look, when it says anything */
  runProps?: DgmRunProps
  /** the line feeds of `text` that are breaks inside a paragraph, by their place among them */
  softBreaks?: number[]
  /** an assistant of the item it is under, which an organisation chart sets beside the line down */
  asst?: true
  /** how an organisation chart sets what is under it, when its presentation point chooses */
  hierBranch?: DgmHierBranch
  children?: DgmDataNode[]
}

// the size is the layout's to give, and the proofing marks are not formatting
const NOT_FORMAT = /\s(?:sz|dirty|err|smtClean)="[^"]*"/g

function pointRunProps(body: string): DgmRunProps | undefined {
  const m = /<a:rPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:rPr>)/.exec(body)
  if (!m) return undefined
  const props = { attrs: m[1]!.replace(NOT_FORMAT, ''), inner: m[2] ?? '' }
  return props.attrs.trim() || props.inner ? props : undefined
}

/** The item tree of a data part, in document order; empty when the part has no document point. */
export function readDgmDataTree(dataXml: string): DgmDataNode[] {
  const nodes = new Map<
    string,
    { text: string; props?: DgmRunProps; soft: number[]; asst?: true }
  >()
  let docId: string | undefined
  const branches = new Map<string, DgmHierBranch>()
  const stated = new Set<string>()
  for (const m of dataXml.matchAll(/<dgm:pt\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dgm:pt>)/g)) {
    const type = attrOf(m[1]!, 'type')
    const modelId = attrOf(m[1]!, 'modelId')
    if (modelId == null) continue
    if (type === 'doc') docId = modelId
    else if (type === 'pres') {
      const of = /\bpresAssocID="([^"]*)"/.exec(m[2] ?? '')?.[1]
      const said = /<dgm:hierBranch\b([^>]*?)\/?>/.exec(m[2] ?? '')
      const val = said ? (attrOf(said[1]!, 'val') ?? 'std') : undefined
      // The first point that states it speaks for the item, as the edit rewrites that one
      if (of != null && said && !stated.has(of)) {
        stated.add(of)
        if (val === 'std' || val === 'hang' || val === 'l' || val === 'r') branches.set(of, val)
      }
    } else if (type == null || type === 'node' || type === 'asst')
      nodes.set(modelId, {
        text: pointText(m[2] ?? ''),
        props: pointRunProps(m[2] ?? ''),
        soft: pointSoftBreaks(m[2] ?? ''),
        ...(type === 'asst' ? { asst: true as const } : {}),
      })
  }
  if (docId == null) return []
  const byParent = new Map<
    string,
    Array<{ id: string; order: number; sib?: string; cxn?: string }>
  >()
  for (const m of dataXml.matchAll(/<dgm:cxn\b([^>]*?)\/?>/g)) {
    const type = attrOf(m[1]!, 'type')
    if (type != null && type !== 'parOf') continue
    const src = attrOf(m[1]!, 'srcId')
    const dest = attrOf(m[1]!, 'destId')
    if (src == null || dest == null || !nodes.has(dest)) continue
    const sib = attrOf(m[1]!, 'sibTransId')
    const cxn = attrOf(m[1]!, 'modelId')
    const list = byParent.get(src) ?? []
    list.push({
      id: dest,
      order: Number(attrOf(m[1]!, 'srcOrd') ?? 0),
      ...(sib ? { sib } : {}),
      ...(cxn ? { cxn } : {}),
    })
    byParent.set(src, list)
  }
  const seen = new Set<string>()
  const build = (parent: string): DgmDataNode[] =>
    (byParent.get(parent) ?? [])
      .sort((a, b) => a.order - b.order)
      .flatMap((c) => {
        if (seen.has(c.id)) return []
        seen.add(c.id)
        const children = build(c.id)
        return [
          {
            modelId: c.id,
            text: nodes.get(c.id)?.text ?? '',
            ...(c.cxn ? { cxnId: c.cxn } : {}),
            ...(c.sib ? { sibTransId: c.sib } : {}),
            ...(nodes.get(c.id)?.props ? { runProps: nodes.get(c.id)!.props } : {}),
            ...(nodes.get(c.id)?.soft.length ? { softBreaks: nodes.get(c.id)!.soft } : {}),
            // an assistant is one of the item it is under: at the top there is no such item
            ...(nodes.get(c.id)?.asst && parent !== docId ? { asst: true as const } : {}),
            ...(branches.has(c.id) ? { hierBranch: branches.get(c.id)! } : {}),
            ...(children.length ? { children } : {}),
          },
        ]
      })
  return build(docId)
}

/** The items of a data part, as the text pane edits them */
export function readDgmItems(dataXml: string): SmartArtNode[] {
  const strip = (n: DgmDataNode): SmartArtNode => ({
    text: n.text,
    ...(n.children ? { children: n.children.map(strip) } : {}),
  })
  return readDgmDataTree(dataXml).map(strip)
}

const PT_RE = /<dgm:pt\b([^>]*?)(?:\/>|>[\s\S]*?<\/dgm:pt>)/g
const CXN_RE = /<dgm:cxn\b([^>]*?)(?:\/>|>[\s\S]*?<\/dgm:cxn>)/g

/**
 * A data part with new items, keeping what it holds of the items that stay. An
 * item keeps the point at its place among its siblings: that point's id, its
 * properties, its transitions and connection, the presentation points
 * associated with it, and its text as written unless the text changed, which
 * then keeps the look of its first run. Items past the old ones are new points
 * with the look of the first node. Null when the part is not laid out as
 * expected; the caller then writes it afresh.
 */
export function rewriteDgmDataXml(
  dataXml: string,
  items: readonly SmartArtItem[],
  newId: () => string = newModelId,
): string | null {
  const ptsAt = dataXml.indexOf('<dgm:ptLst>')
  const ptsEnd = dataXml.indexOf('</dgm:ptLst>')
  const cxnsAt = dataXml.indexOf('<dgm:cxnLst>')
  const cxnsEnd = dataXml.indexOf('</dgm:cxnLst>')
  if (ptsAt < 0 || ptsEnd < ptsAt || cxnsAt < ptsEnd || cxnsEnd < cxnsAt) return null
  const pts = [...dataXml.slice(ptsAt, ptsEnd).matchAll(PT_RE)].map((m) => ({
    xml: m[0],
    id: attrOf(m[1]!, 'modelId') ?? '',
    type: attrOf(m[1]!, 'type'),
    assoc: /\bpresAssocID="([^"]*)"/.exec(m[0])?.[1],
  }))
  const cxns = [...dataXml.slice(cxnsAt, cxnsEnd).matchAll(CXN_RE)].map((m) => ({
    xml: m[0],
    id: attrOf(m[1]!, 'modelId') ?? '',
    type: attrOf(m[1]!, 'type'),
    src: attrOf(m[1]!, 'srcId'),
    dest: attrOf(m[1]!, 'destId'),
    par: attrOf(m[1]!, 'parTransId'),
    sib: attrOf(m[1]!, 'sibTransId'),
  }))
  const doc = pts.find((p) => p.type === 'doc')
  if (!doc) return null
  const ptById = new Map(pts.map((p) => [p.id, p]))
  const cxnById = new Map(cxns.map((c) => [c.id, c]))
  const oldTree = readDgmDataTree(dataXml)
  const look = oldTree[0]?.runProps

  const outPts: string[] = [doc.xml]
  const outCxns: string[] = []
  const kept = new Set<string>([doc.id])
  const add = (
    parentId: string,
    nodes: readonly SmartArtItem[],
    old: readonly DgmDataNode[],
  ): void => {
    nodes.map(toNode).forEach((node, order) => {
      const was = old[order]
      const wasPt = was ? ptById.get(was.modelId) : undefined
      const wasCxn = was?.cxnId ? cxnById.get(was.cxnId) : undefined
      if (was && wasPt && wasCxn) {
        kept.add(was.modelId)
        outPts.push(
          was.text === node.text
            ? wasPt.xml
            : wasPt.xml.replace(/<dgm:t>[\s\S]*<\/dgm:t>|<dgm:t\/>/, () =>
                nodeTextXml(node.text, was.runProps, keptSoftBreaks(was, node.text)),
              ),
        )
        for (const trans of [wasCxn.par, wasCxn.sib]) {
          const pt = trans ? ptById.get(trans) : undefined
          if (pt) {
            kept.add(pt.id)
            outPts.push(pt.xml)
          }
        }
        outCxns.push(wasCxn.xml)
        add(was.modelId, node.children ?? [], was.children ?? [])
        return
      }
      const [nodeId, cxnId, parTrans, sibTrans] = [newId(), newId(), newId(), newId()]
      outPts.push(
        `<dgm:pt modelId="${nodeId}"><dgm:prSet/><dgm:spPr/>${nodeTextXml(node.text, look)}</dgm:pt>`,
        `<dgm:pt modelId="${parTrans}" type="parTrans" cxnId="${cxnId}"><dgm:prSet/><dgm:spPr/>${EMPTY_TEXT}</dgm:pt>`,
        `<dgm:pt modelId="${sibTrans}" type="sibTrans" cxnId="${cxnId}"><dgm:prSet/><dgm:spPr/>${EMPTY_TEXT}</dgm:pt>`,
      )
      outCxns.push(
        `<dgm:cxn modelId="${cxnId}" srcId="${parentId}" destId="${nodeId}" srcOrd="${order}" destOrd="0" ` +
          `parTransId="${parTrans}" sibTransId="${sibTrans}"/>`,
      )
      add(nodeId, node.children ?? [], [])
    })
  }
  add(doc.id, items, oldTree)
  // what presents a point that stays, stays with it; the application that lays the diagram
  // out makes the rest again
  const pres = pts.filter((p) => p.type === 'pres' && p.assoc != null && kept.has(p.assoc))
  for (const p of pres) kept.add(p.id)
  const presCxns = cxns.filter(
    (c) =>
      (c.type === 'presOf' || c.type === 'presParOf') &&
      c.src != null &&
      c.dest != null &&
      kept.has(c.src) &&
      kept.has(c.dest),
  )
  return (
    `${dataXml.slice(0, ptsAt)}<dgm:ptLst>${outPts.join('')}${pres.map((p) => p.xml).join('')}</dgm:ptLst>` +
    `<dgm:cxnLst>${outCxns.join('')}${presCxns.map((c) => c.xml).join('')}` +
    dataXml.slice(cxnsEnd)
  )
}

/** The slide relationship a data part names for its cached drawing */
export const dgmDrawingRelId = (dataXml: string): string | undefined =>
  /<dsp:dataModelExt\b[^>]*\brelId="([^"]+)"/.exec(dataXml)?.[1]

const EMPTY_MODEL = '<dgm:dataModel><dgm:ptLst/><dgm:bg/><dgm:whole/></dgm:dataModel>'

interface ProcessSpec {
  /** a step's height over its width */
  stepAspect: number
  /** the space between two steps over a step's width */
  linkSpace: number
  /** the arrow's thickness over that space */
  linkThickness: number
  /** the clearance at each end of the arrow over that space */
  linkPad: number
  /** corner radius of a step over its shorter side */
  corner: number
  /** text margin over the font size */
  margin: number
  maxFontPt: number
  minFontPt: number
}

// Basic Process as its definition states it and as the cached drawing follows it. The numbers of
// version 2 are those PowerPoint's own Basic Process draws: a step 0.6 as tall as wide, a space
// of 0.4 of a step, and in it an arrow 0.212 of a step long and 0.248 thick.
const PROCESS: Record<DgmLayoutVersion, ProcessSpec> = {
  1: {
    stepAspect: 0.6,
    linkSpace: 0.35,
    linkThickness: 0.6,
    linkPad: 0.2,
    corner: 0.1,
    margin: 0.3,
    maxFontPt: 65,
    minFontPt: 5,
  },
  2: {
    stepAspect: 0.6,
    linkSpace: 0.4,
    linkThickness: 0.62,
    linkPad: 0.235,
    corner: 0.1,
    margin: 0.3,
    maxFontPt: 65,
    minFontPt: 5,
  },
}

export function basicProcessLayoutNode(): string {
  const p = PROCESS[DGM_LAYOUT_VERSION]
  const margins = (['lMarg', 'rMarg', 'tMarg', 'bMarg'] as const)
    .map((side) => `<dgm:constr type="${side}" refType="primFontSz" fact="${p.margin}"/>`)
    .join('')
  const shrink = `<dgm:ruleLst><dgm:rule type="primFontSz" val="${p.minFontPt}" fact="NaN" max="NaN"/></dgm:ruleLst>`
  // A size that follows another of the same node is stated on the node, as the arrow's
  // thickness is: PowerPoint honours that form, and did not honour a step's height stated
  // from its parent.
  const step =
    '<dgm:layoutNode name="step" styleLbl="node1">' +
    '<dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>' +
    '<dgm:alg type="tx"/>' +
    `<dgm:shape type="roundRect" r:blip=""><dgm:adjLst><dgm:adj idx="1" val="${p.corner}"/></dgm:adjLst></dgm:shape>` +
    '<dgm:presOf axis="desOrSelf" ptType="node"/>' +
    `<dgm:constrLst><dgm:constr type="h" refType="w" fact="${p.stepAspect}"/>${margins}</dgm:constrLst>${shrink}` +
    '</dgm:layoutNode>'
  const link =
    '<dgm:layoutNode name="link" styleLbl="sibTrans2D1">' +
    '<dgm:alg type="conn"><dgm:param type="begPts" val="auto"/><dgm:param type="endPts" val="auto"/></dgm:alg>' +
    '<dgm:shape type="conn" r:blip=""><dgm:adjLst/></dgm:shape>' +
    '<dgm:presOf axis="self"/>' +
    '<dgm:constrLst>' +
    `<dgm:constr type="h" refType="w" fact="${p.linkThickness}"/>` +
    '<dgm:constr type="connDist"/>' +
    `<dgm:constr type="begPad" refType="connDist" fact="${p.linkPad}"/>` +
    `<dgm:constr type="endPad" refType="connDist" fact="${p.linkPad}"/>` +
    '</dgm:constrLst><dgm:ruleLst/>' +
    '<dgm:layoutNode name="linkText">' +
    '<dgm:alg type="tx"><dgm:param type="autoTxRot" val="grav"/></dgm:alg>' +
    '<dgm:shape type="conn" r:blip="" hideGeom="1"><dgm:adjLst/></dgm:shape>' +
    '<dgm:presOf axis="self"/>' +
    '<dgm:constrLst><dgm:constr type="lMarg"/><dgm:constr type="rMarg"/><dgm:constr type="tMarg"/><dgm:constr type="bMarg"/></dgm:constrLst>' +
    shrink +
    '</dgm:layoutNode></dgm:layoutNode>'
  // steps and arrows sit on the middle line of the frame, and the row in its middle
  const centred =
    '<dgm:param type="nodeVertAlign" val="mid"/><dgm:param type="vertAlign" val="mid"/>' +
    '<dgm:param type="horzAlign" val="ctr"/>'
  return (
    '<dgm:layoutNode name="flow">' +
    '<dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>' +
    '<dgm:choose name="direction">' +
    `<dgm:if name="leftToRight" func="var" arg="dir" op="equ" val="norm"><dgm:alg type="lin">${centred}</dgm:alg></dgm:if>` +
    `<dgm:else name="rightToLeft"><dgm:alg type="lin"><dgm:param type="linDir" val="fromR"/>${centred}</dgm:alg></dgm:else>` +
    '</dgm:choose>' +
    '<dgm:shape r:blip=""><dgm:adjLst/></dgm:shape>' +
    '<dgm:presOf/>' +
    '<dgm:constrLst>' +
    '<dgm:constr type="w" for="ch" forName="step" refType="w"/>' +
    `<dgm:constr type="w" for="ch" forName="link" refType="w" refFor="ch" refForName="step" fact="${p.linkSpace}"/>` +
    // one size for every step: the largest at which the fullest of them still fits
    `<dgm:constr type="primFontSz" for="ch" forName="step" op="equ" val="${p.maxFontPt}"/>` +
    `<dgm:constr type="primFontSz" for="des" forName="linkText" op="equ" val="${p.maxFontPt}"/>` +
    '</dgm:constrLst><dgm:ruleLst/>' +
    '<dgm:forEach name="steps" axis="ch" ptType="node">' +
    step +
    `<dgm:forEach name="links" axis="followSib" ptType="sibTrans" cnt="1">${link}</dgm:forEach>` +
    '</dgm:forEach>' +
    '</dgm:layoutNode>'
  )
}

/** A layout part around its root layout node; under `id` when it replaces a part that has that one. */
export function dgmLayoutDefXml(key: DgmLayoutKey, layoutNode: string, id?: string): string {
  const spec = LAYOUTS[key]
  return (
    `${XML_DECL}<dgm:layoutDef xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}" uniqueId="${escapeXmlAttr(id ?? spec.id)}">` +
    `<dgm:title val="${escapeXmlAttr(spec.title)}"/><dgm:desc val="${escapeXmlAttr(spec.desc)}"/>` +
    `<dgm:catLst><dgm:cat type="${spec.category}" pri="1000"/></dgm:catLst>` +
    `<dgm:sampData useDef="1">${EMPTY_MODEL}</dgm:sampData>` +
    `<dgm:styleData useDef="1">${EMPTY_MODEL}</dgm:styleData>` +
    `<dgm:clrData useDef="1">${EMPTY_MODEL}</dgm:clrData>` +
    `${layoutNode}</dgm:layoutDef>`
  )
}

const FLAT_SCENE =
  '<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>'
const NO_COLOR = '<a:scrgbClr r="0" g="0" b="0"/>'

/** The labels this app's layouts name, with the theme line and fill each takes and its text colour */
export const DGM_STYLE_LABELS = {
  // a node, and the arrow after it
  node1: { line: 2, fill: 1, text: 'lt1' },
  sibTrans2D1: { line: 0, fill: 1, text: 'lt1' },
  // a shape behind the nodes, and text that stands on the slide itself
  // a node others show through
  vennNode1: { line: 2, fill: 1, text: 'tx1' },
  bgShp: { line: 0, fill: 1, text: 'dk1' },
  revTx: { line: 0, fill: 0, text: 'tx1' },
  // a node in a row of its like, a paler box that goes with it, and a light box on a shape
  alignNode1: { line: 2, fill: 1, text: 'lt1' },
  alignAccFollowNode1: { line: 2, fill: 1, text: 'dk1' },
  fgAcc1: { line: 2, fill: 1, text: 'dk1' },
  // a line from an item to what is under it
  parChTrans1D2: { line: 2, fill: 0, text: 'tx1' },
  // a shape a picture goes in, and a shape over the nodes
  fgImgPlace1: { line: 2, fill: 1, text: 'lt1' },
  fgShp: { line: 2, fill: 1, text: 'lt1' },
} as const
export type DgmStyleLabel = keyof typeof DGM_STYLE_LABELS

export const shapeStyleXml = (
  prefix: 'dgm' | 'dsp',
  line: number,
  fill = 1,
  text = 'lt1',
  /** the text colour as a colour element, when it is not just a colour of the theme */
  textXml?: string,
): string =>
  `<${prefix}:style><a:lnRef idx="${line}">${NO_COLOR}</a:lnRef><a:fillRef idx="${fill}">${NO_COLOR}</a:fillRef>` +
  `<a:effectRef idx="0">${NO_COLOR}</a:effectRef><a:fontRef idx="minor">${textXml ?? `<a:schemeClr val="${text}"/>`}</a:fontRef></${prefix}:style>`

/** `textXml`: the colour the diagram's colours part gives the label's text, where it has one */
export const labelStyleXml = (
  prefix: 'dgm' | 'dsp',
  label: DgmStyleLabel,
  textXml?: string,
): string => {
  const l = DGM_STYLE_LABELS[label]
  return shapeStyleXml(prefix, l.line, l.fill, l.text, textXml)
}

/** A flat quick style: theme line and fill, no effects. */
export function buildDgmQuickStyleXml(): string {
  const labels = (Object.keys(DGM_STYLE_LABELS) as DgmStyleLabel[])
    .map(
      (name) =>
        `<dgm:styleLbl name="${name}">${FLAT_SCENE}<dgm:sp3d/><dgm:txPr/>${labelStyleXml('dgm', name)}</dgm:styleLbl>`,
    )
    .join('')
  return (
    `${XML_DECL}<dgm:styleDef xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}" uniqueId="${DGM_QUICK_STYLE_ID}">` +
    '<dgm:title val="Simple"/><dgm:desc val=""/>' +
    `<dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst>${FLAT_SCENE}${labels}</dgm:styleDef>`
  )
}

const ACCENT = '<a:schemeClr val="accent1"/>'
const ACCENT_LIGHT = '<a:schemeClr val="accent1"><a:tint val="60000"/></a:schemeClr>'
const ACCENT_PALE = '<a:schemeClr val="accent1"><a:tint val="40000"/></a:schemeClr>'
const ACCENT_HALF = '<a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr>'
const ACCENT_SOFT =
  '<a:schemeClr val="accent1"><a:alpha val="90000"/><a:tint val="40000"/></a:schemeClr>'
const ACCENT_MID = '<a:schemeClr val="accent1"><a:tint val="50000"/></a:schemeClr>'
const ACCENT_DEEP = '<a:schemeClr val="accent1"><a:shade val="60000"/></a:schemeClr>'
const LIGHT_BOX = '<a:schemeClr val="lt1"><a:alpha val="90000"/></a:schemeClr>'
const LIGHT = '<a:schemeClr val="lt1"/>'
const CLEAR = '<a:schemeClr val="lt1"><a:alpha val="0"/></a:schemeClr>'
const TEXT_DARK = '<a:schemeClr val="tx1"/>'
const DARK = '<a:schemeClr val="dk1"/>'

/**
 * Colours taken from the theme: accent 1 nodes with a light outline, lighter arrows, a paler
 * shape behind, and dark text where it stands on the slide.
 */
export function buildDgmColorsXml(): string {
  const label = (name: DgmStyleLabel, fill: string, line: string, text = LIGHT): string =>
    `<dgm:styleLbl name="${name}"><dgm:fillClrLst meth="repeat">${fill}</dgm:fillClrLst>` +
    `<dgm:linClrLst meth="repeat">${line}</dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/>` +
    `<dgm:txFillClrLst meth="repeat">${text}</dgm:txFillClrLst><dgm:txEffectClrLst/></dgm:styleLbl>`
  return (
    `${XML_DECL}<dgm:colorsDef xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}" uniqueId="${DGM_COLORS_ID}">` +
    '<dgm:title val="Accent 1"/><dgm:desc val=""/>' +
    '<dgm:catLst><dgm:cat type="accent1" pri="11200"/></dgm:catLst>' +
    label('node1', ACCENT, LIGHT) +
    label('sibTrans2D1', ACCENT_LIGHT, ACCENT_LIGHT) +
    label('vennNode1', ACCENT_HALF, LIGHT, TEXT_DARK) +
    label('bgShp', ACCENT_PALE, ACCENT_PALE, DARK) +
    label('revTx', CLEAR, CLEAR, TEXT_DARK) +
    label('alignNode1', ACCENT, ACCENT) +
    label('alignAccFollowNode1', ACCENT_SOFT, ACCENT_SOFT, DARK) +
    label('fgAcc1', LIGHT_BOX, ACCENT, DARK) +
    label('parChTrans1D2', ACCENT_DEEP, ACCENT_DEEP, TEXT_DARK) +
    label('fgImgPlace1', ACCENT_MID, LIGHT) +
    label('fgShp', ACCENT_LIGHT, LIGHT) +
    '</dgm:colorsDef>'
  )
}

/** The colours a diagram's shapes take: a colour element for each, null for no outline */
export interface DgmColors {
  fill: string
  line: string | null
  linkFill: string
  /** the shape behind the nodes */
  backFill: string
}

const firstColor = (colorsXml: string, label: string, list: string): string | null | undefined => {
  const block = new RegExp(
    `<dgm:styleLbl\\b[^>]*\\bname="${label}"[^>]*>([\\s\\S]*?)<\\/dgm:styleLbl>`,
  ).exec(colorsXml)?.[1]
  if (block == null) return undefined
  const inner = new RegExp(`<dgm:${list}\\b[^>]*?(?:\\/>|>([\\s\\S]*?)<\\/dgm:${list}>)`).exec(
    block,
  )
  if (!inner) return undefined
  // the first colour of the list: every step of a diagram this app writes has the same
  const color = /<a:(\w+Clr)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/.exec(inner[1] ?? '')
  return color ? color[0] : null
}

/**
 * The colour a colours part gives the text of a label's shapes. PowerPoint takes the text
 * colour from there whatever the drawing says, so a drawing for other readers says the same.
 */
export const dgmLabelText = (
  colorsXml: string | undefined,
  label: DgmStyleLabel,
): string | undefined => firstColor(colorsXml ?? '', label, 'txFillClrLst') ?? undefined

/** What the colours part says of a step and of an arrow; this app's defaults where it says nothing */
export function readDgmColors(
  colorsXml: string | undefined,
  node: DgmStyleLabel = 'node1',
): DgmColors {
  const xml = colorsXml ?? ''
  const line = firstColor(xml, node, 'linClrLst')
  return {
    fill: firstColor(xml, node, 'fillClrLst') ?? (node === 'vennNode1' ? ACCENT_HALF : ACCENT),
    line: line === undefined ? LIGHT : line,
    linkFill: firstColor(xml, 'sibTrans2D1', 'fillClrLst') ?? ACCENT_LIGHT,
    backFill: firstColor(xml, 'bgShp', 'fillClrLst') ?? ACCENT_PALE,
  }
}

const LABEL_COLORS: Partial<Record<DgmStyleLabel, { fill: string; line: string }>> = {
  alignNode1: { fill: ACCENT, line: ACCENT },
  alignAccFollowNode1: { fill: ACCENT_SOFT, line: ACCENT_SOFT },
  fgAcc1: { fill: LIGHT_BOX, line: ACCENT },
  parChTrans1D2: { fill: ACCENT_DEEP, line: ACCENT_DEEP },
  fgImgPlace1: { fill: ACCENT_MID, line: LIGHT },
  fgShp: { fill: ACCENT_LIGHT, line: LIGHT },
}

/** The fill and outline a label gives a shape: the colours part's, else this app's own */
export function readDgmLabelColors(
  colorsXml: string | undefined,
  label: DgmStyleLabel,
): { fill: string; line: string | null } {
  const own = LABEL_COLORS[label] ?? { fill: ACCENT, line: LIGHT }
  const line = firstColor(colorsXml ?? '', label, 'linClrLst')
  return {
    fill: firstColor(colorsXml ?? '', label, 'fillClrLst') ?? own.fill,
    line: line === undefined ? own.line : line,
  }
}

const srgb = (hex: string): string =>
  `<a:srgbClr val="${hex.replace(/^#/, '').slice(0, 6).toUpperCase()}"/>`

/** The colours part with a step's fill or outline colour replaced; null when it has no step label. */
export function patchDgmColorsXml(
  colorsXml: string,
  patch: { fill?: string; line?: string },
  node: DgmStyleLabel = 'node1',
): string | null {
  const label = new RegExp(
    `<dgm:styleLbl\\b[^>]*\\bname="${node}"[^>]*>[\\s\\S]*?<\\/dgm:styleLbl>`,
  ).exec(colorsXml)
  if (!label) return null
  const set = (block: string, list: string, color: string | undefined): string =>
    color == null
      ? block
      : block.replace(
          new RegExp(`<dgm:${list}\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/dgm:${list}>)`),
          () => `<dgm:${list} meth="repeat">${color}</dgm:${list}>`,
        )
  // circles that overlap stay see-through in the colour picked for them
  const fill =
    patch.fill && node === 'vennNode1'
      ? srgb(patch.fill).replace('/>', '><a:alpha val="50000"/></a:srgbClr>')
      : patch.fill && srgb(patch.fill)
  const next = set(
    set(label[0], 'fillClrLst', fill || undefined),
    'linClrLst',
    patch.line && srgb(patch.line),
  )
  return colorsXml.slice(0, label.index) + next + colorsXml.slice(label.index + label[0].length)
}

/** What a font pick can say of a diagram's text; the size stays the layout's */
export interface DgmTextPatch {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  /** #RRGGBB */
  color?: string
  fontFamily?: string
}

function patchRunProps(props: DgmRunProps, patch: DgmTextPatch): DgmRunProps {
  let { attrs, inner } = props
  const flag = (name: string, value: string | undefined): void => {
    if (value === undefined) return
    attrs = `${attrs.replace(new RegExp(`\\s${name}="[^"]*"`), '')} ${name}="${value}"`
  }
  flag('b', patch.bold == null ? undefined : patch.bold ? '1' : '0')
  flag('i', patch.italic == null ? undefined : patch.italic ? '1' : '0')
  flag('u', patch.underline == null ? undefined : patch.underline ? 'sng' : 'none')
  if (patch.color) {
    const fill = `<a:solidFill>${srgb(patch.color)}</a:solidFill>`
    const FILL =
      /<a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/
    // schema order: the outline, then the fill, then the rest
    const ln = /^<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)/.exec(inner)?.[0] ?? ''
    inner = FILL.test(inner) ? inner.replace(FILL, () => fill) : ln + fill + inner.slice(ln.length)
  }
  if (patch.fontFamily) {
    const face = `<a:latin typeface="${escapeXmlAttr(patch.fontFamily)}"/>`
    const LATIN = /<a:latin\b[^>]*?\/>/
    if (LATIN.test(inner)) inner = inner.replace(LATIN, () => face)
    else {
      // before the faces and links that follow it in the schema, after everything else
      const at = inner.search(/<a:(?:ea|cs|sym|hlinkClick|hlinkMouseOver|rtl|extLst)\b/)
      inner = at < 0 ? inner + face : inner.slice(0, at) + face + inner.slice(at)
    }
  }
  return { attrs, inner }
}

/** The data part with a font pick laid on the runs of every node, whatever its level. */
export function patchDgmDataText(dataXml: string, patch: DgmTextPatch): string {
  const RPR = /<a:rPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:rPr>)/
  return dataXml.replace(PT_RE, (pt, attrs: string) => {
    const type = attrOf(attrs, 'type')
    if (type != null && type !== 'node' && type !== 'asst') return pt
    return pt.replace(/<a:r>([\s\S]*?)<\/a:r>/g, (_run, body: string) => {
      const m = RPR.exec(body)
      const next = rPrXml(patchRunProps({ attrs: m?.[1] ?? '', inner: m?.[2] ?? '' }, patch))
      return `<a:r>${m ? body.replace(RPR, () => next) : next + body}</a:r>`
    })
  })
}

export const EMU_PER_PT = 12700

export interface TextLine {
  text: string
  level: number
  props?: DgmRunProps
  softBreaks?: readonly number[]
}

export function nodeLines(node: DgmDataNode): TextLine[] {
  const line = (n: DgmDataNode, level: number): TextLine => ({
    text: n.text,
    level,
    ...(n.runProps ? { props: n.runProps } : {}),
    ...(n.softBreaks ? { softBreaks: n.softBreaks } : {}),
  })
  const out: TextLine[] = [line(node, 0)]
  const walk = (children: readonly DgmDataNode[] | undefined, level: number): void => {
    for (const c of children ?? []) {
      out.push(line(c, level))
      walk(c.children, level + 1)
    }
  }
  walk(node.children, 1)
  return out
}

// a rough advance, in ems: full width for CJK and other wide scripts, half for the rest
const roughAdvanceEm = (ch: string): number =>
  /[\u2E80-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFF00-\uFFEF]/.test(ch) ? 1 : 0.52

// Advances of U+0020 to U+007E in the face a diagram's text is set in by default (Calibri,
// and Carlito, which is metric-compatible with it), in 1/2048 em. The drawing is compared byte
// for byte with what this file writes, so it cannot be measured with whatever fonts a machine has.
// prettier-ignore
const LATIN_ADVANCE = [
  463, 667, 821, 1020, 1038, 1464, 1397, 452, 621, 621, 1020, 1020, 511, 627, 517, 791,
  1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 548, 548, 1020, 1020, 1020, 949,
  1831, 1185, 1114, 1092, 1260, 1000, 941, 1292, 1276, 516, 653, 1064, 861, 1751, 1322, 1356,
  1058, 1378, 1112, 941, 998, 1314, 1162, 1822, 1063, 998, 959, 628, 791, 628, 1020, 1020,
  596, 981, 1076, 866, 1076, 1019, 625, 964, 1076, 470, 490, 931, 470, 1636, 1076, 1080,
  1076, 1076, 714, 801, 686, 1076, 925, 1464, 887, 927, 809, 644, 943, 644, 1020,
]
// prettier-ignore
const LATIN_ADVANCE_BOLD = [
  463, 667, 898, 1020, 1038, 1493, 1443, 478, 638, 638, 1020, 1020, 528, 627, 547, 880,
  1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 565, 565, 1020, 1020, 1020, 949,
  1840, 1241, 1148, 1084, 1291, 999, 940, 1305, 1292, 546, 678, 1120, 866, 1790, 1349, 1385,
  1090, 1405, 1153, 968, 1014, 1337, 1211, 1856, 1128, 1064, 979, 665, 880, 665, 1020, 1020,
  615, 1011, 1099, 857, 1099, 1031, 648, 971, 1099, 503, 523, 983, 503, 1666, 1099, 1101,
  1099, 1099, 728, 817, 710, 1099, 969, 1526, 941, 970, 814, 704, 973, 704, 1020,
]

type Measure = (s: string) => number

const roughWidthEm: Measure = (s) => [...s].reduce((sum, ch) => sum + roughAdvanceEm(ch), 0)

const latinWidthEm =
  (bold: boolean): Measure =>
  (s) => {
    const table = bold ? LATIN_ADVANCE_BOLD : LATIN_ADVANCE
    let em = 0
    for (const ch of s) em += (table[ch.charCodeAt(0) - 0x20] ?? NaN) / 2048 || roughAdvanceEm(ch)
    return em
  }

/** Lines a text takes when wrapped at `widthPt`, or null when a single word cannot fit. */
function wrappedLines(
  text: string,
  sizePt: number,
  widthPt: number,
  widthEm: Measure,
  spaceEm: number,
): number | null {
  let lines = 0
  for (const hard of text.split('\n')) {
    let used = 0
    lines += 1
    for (const word of hard.split(/\s+/).filter(Boolean)) {
      const w = widthEm(word) * sizePt
      if (w > widthPt) return null
      const gap = used > 0 ? spaceEm * sizePt : 0
      if (used + gap + w > widthPt) {
        lines += 1
        used = w
      } else used += gap + w
    }
  }
  return lines
}

/** The first definition's size, shared by every step, at which each step's text fits its box. */
function fitFontPtV1(nodes: readonly TextLine[][], wEmu: number, hEmu: number): number {
  const p = PROCESS[1]
  for (let size = p.maxFontPt; size > p.minFontPt; size -= size > 20 ? 2 : 1) {
    const inner = (emu: number) => emu / EMU_PER_PT - 2 * p.margin * size
    const fits = nodes.every((lines) => {
      let total = 0
      for (const line of lines) {
        const indent = line.level * 0.9 * size
        const n = wrappedLines(line.text, size, inner(wEmu) - indent, roughWidthEm, 0.26)
        if (n == null) return false
        total += n
      }
      return total * size * 1.2 <= inner(hEmu)
    })
    if (fits) return size
  }
  return p.minFontPt
}

// What PowerPoint's text fit was measured to do in a step of the second definition, from the
// sizes it chose for this layout:
// - the text has the step less the part of it the round corners cut off, and in that a margin
//   of 0.3 of the size on each side;
// - a word is never broken, and lines are 90% of the face's line height (1.2207 em);
// - text of a second level or deeper is 0.78 of the size, hung on a bullet whose indent goes
//   by that size in quarters of 0.25 in;
// - the space after a paragraph (35% of its size, 15% below the top level) counts only in a
//   step that has more than one paragraph, and then after every one of them.
const LINE_EM = 1.2207 * 0.9
const SUB_LEVEL = 0.78
const SPACE_AFTER_PCT = { top: 35, sub: 15 }
const BULLET_STEP_EMU = 57150

export const levelSizePt = (sizePt: number, level: number): number =>
  level === 0 ? sizePt : Math.round(sizePt * SUB_LEVEL)

const bulletIndentEmu = (subSizePt: number): number =>
  BULLET_STEP_EMU *
  (subSizePt < 12 ? 1 : subSizePt < 16 ? 2 : subSizePt < 20 ? 3 : subSizePt < 28 ? 4 : 5)

const isBold = (line: TextLine): boolean => /\sb="1"/.test(line.props?.attrs ?? '')

const METRIC_FACES = new Set(['calibri', 'carlito', 'carlito go'])

/** How a line's words are measured: by the advances above in the face they are of, roughly in any other */
function lineMeasure(line: TextLine, themeFace: string | undefined): [Measure, number] {
  const own = /<a:latin\b[^>]*\btypeface="([^"]*)"/.exec(line.props?.inner ?? '')?.[1]
  const face = own == null || own === '+mn-lt' ? themeFace : own
  if (face != null && !METRIC_FACES.has(face.toLowerCase())) return [roughWidthEm, 0.26]
  const widthEm = latinWidthEm(isBold(line))
  return [widthEm, widthEm(' ')]
}

/** The part of a step its text has: the box less what the round corners take */
export function textBox<T extends { x: number; y: number; cx: number; cy: number }>(
  box: T,
  corner: number,
): { x: number; y: number; cx: number; cy: number } {
  const inset = Math.min(box.cx, box.cy) * corner * (1 - Math.SQRT1_2)
  return { x: box.x + inset, y: box.y + inset, cx: box.cx - 2 * inset, cy: box.cy - 2 * inset }
}

/** The largest size, shared by every step, at which each step's text fits the part of it text has. */
function fitFontPt(
  nodes: readonly TextLine[][],
  wEmu: number,
  hEmu: number,
  version: DgmLayoutVersion,
  themeFace: string | undefined,
): number {
  if (version === 1) return fitFontPtV1(nodes, wEmu, hEmu)
  return fitTextPt(nodes, () => ({ cx: wEmu, cy: hEmu }), PROCESS[version].margin, themeFace)
}

export const DGM_MAX_FONT_PT = 65
export const DGM_MIN_FONT_PT = 5

/**
 * The height, in points, the paragraphs of one shape take at a size when wrapped at a width;
 * null when a word is wider than that. `sizePt` is the size of the paragraphs at `topLevel`.
 */
export function textHeightPt(
  lines: readonly TextLine[],
  sizePt: number,
  widthPt: number,
  themeFace: string | undefined,
  topLevel = 0,
): number | null {
  let height = 0
  for (const line of lines) {
    const depth = line.level - topLevel
    const pt = levelSizePt(sizePt, depth)
    const indent = line.level ? (bulletIndentEmu(pt) * line.level) / EMU_PER_PT : 0
    const [widthEm, spaceEm] = lineMeasure(line, themeFace)
    const n = wrappedLines(line.text, pt, widthPt - indent, widthEm, spaceEm)
    if (n == null) return null
    height += n * pt * LINE_EM
    if (lines.length > 1)
      height += (pt * (line.level ? SPACE_AFTER_PCT.sub : SPACE_AFTER_PCT.top)) / 100
  }
  return height
}

/**
 * The height of a block of bulleted paragraphs that are all of one size, whatever their level:
 * between two paragraphs there is 15% of a line of the face. Null when a word is too wide.
 */
export function bulletBlockHeightPt(
  lines: readonly TextLine[],
  sizePt: number,
  widthPt: number,
  themeFace: string | undefined,
): number | null {
  let height = (lines.length - 1) * sizePt * (LINE_EM / 0.9) * (SPACE_AFTER_PCT.sub / 100)
  for (const line of lines) {
    const indent = (bulletIndentEmu(sizePt) * line.level) / EMU_PER_PT
    const [widthEm, spaceEm] = lineMeasure(line, themeFace)
    const n = wrappedLines(line.text, sizePt, widthPt - indent, widthEm, spaceEm)
    if (n == null) return null
    height += n * sizePt * LINE_EM
  }
  return height
}

/**
 * The largest size, shared by every node, at which each node's text fits the area it has
 * at that size, less a margin of `margin` of the size on each side.
 */
export function fitTextPt(
  nodes: readonly TextLine[][],
  area: (sizePt: number, node: number) => { cx: number; cy: number },
  margin: number | Record<'l' | 'r' | 't' | 'b', number>,
  themeFace: string | undefined,
): number {
  const across = typeof margin === 'number' ? 2 * margin : margin.l + margin.r
  const down = typeof margin === 'number' ? 2 * margin : margin.t + margin.b
  for (let size = DGM_MAX_FONT_PT; size > DGM_MIN_FONT_PT; size--) {
    const fits = nodes.every((lines, i) => {
      const { cx, cy } = area(size, i)
      const height = textHeightPt(lines, size, cx / EMU_PER_PT - across * size, themeFace)
      return height != null && height <= cy / EMU_PER_PT - down * size
    })
    if (fits) return size
  }
  return DGM_MIN_FONT_PT
}

export const xfrm = (tag: string, b: { x: number; y: number; cx: number; cy: number }): string =>
  `<${tag}><a:off x="${Math.round(b.x)}" y="${Math.round(b.y)}"/><a:ext cx="${Math.round(b.cx)}" cy="${Math.round(b.cy)}"/></${tag}>`

export const DSP_NV = '<dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>'

const spacingXml = (afterPct: number): string =>
  '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef>' +
  `<a:spcAft><a:spcPct val="${afterPct * 1000}"/></a:spcAft>`

/** The runs of each paragraph of an item: one paragraph for each the item's text has */
const runsXml = (line: TextLine, sizePt: number): string[] => {
  const props = line.props ?? NO_RUN_PROPS
  const sz = ` sz="${Math.round(sizePt * 100)}"`
  return textParagraphs(line.text, line.softBreaks).map((pieces) =>
    // a paragraph with no text has no run, as PowerPoint writes it
    pieces.some(Boolean)
      ? pieces
          .map((part) => `<a:r>${rPrXml(props, sz)}<a:t>${escapeXmlText(part)}</a:t></a:r>`)
          .join(`<a:br>${rPrXml(props, sz)}</a:br>`)
      : `<a:endParaRPr${sz}/>`,
  )
}

const paragraphsXml = (pPr: string, line: TextLine, sizePt: number): string =>
  runsXml(line, sizePt)
    .map((runs) => `<a:p>${pPr}${runs}</a:p>`)
    .join('')

function paragraphXmlV1(line: TextLine, sizePt: number): string {
  if (line.level === 0) return paragraphsXml('<a:pPr algn="ctr"><a:buNone/></a:pPr>', line, sizePt)
  const indent = Math.round(0.9 * sizePt * EMU_PER_PT)
  return paragraphsXml(
    `<a:pPr marL="${indent * line.level}" lvl="${Math.min(line.level, 8)}" indent="${-indent}" algn="l">` +
      '<a:buChar char="\u2022"/></a:pPr>',
    line,
    sizePt,
  )
}

/**
 * An item's paragraphs as PowerPoint writes them: a step with deeper text is set from the
 * left. `sizePt` is the size of the paragraphs at `topLevel`, the shallowest level the shape
 * holds.
 */
export function paragraphXml(line: TextLine, sizePt: number, alone: boolean, topLevel = 0): string {
  if (line.level === 0) {
    return paragraphsXml(
      `<a:pPr algn="${alone ? 'ctr' : 'l'}">${spacingXml(SPACE_AFTER_PCT.top)}<a:buNone/></a:pPr>`,
      line,
      sizePt,
    )
  }
  const pt = levelSizePt(sizePt, line.level - topLevel)
  const indent = bulletIndentEmu(pt)
  return paragraphsXml(
    `<a:pPr marL="${indent * line.level}" lvl="${Math.min(line.level, 8)}" indent="${-indent}" algn="l">` +
      `${spacingXml(SPACE_AFTER_PCT.sub)}<a:buChar char="\u2022"/></a:pPr>`,
    line,
    pt,
  )
}

export interface DgmBox {
  kind: 'step' | 'link'
  x: number
  y: number
  cx: number
  cy: number
}

/** Basic Process in a frame: steps as wide as it allows, scaled down together when too tall */
export function basicProcessBoxes(
  n: number,
  cx: number,
  cy: number,
  version: DgmLayoutVersion = DGM_LAYOUT_VERSION,
): DgmBox[] {
  const p = PROCESS[version]
  const stepW = Math.min(cx / (n + (n - 1) * p.linkSpace), cy / p.stepAspect)
  const stepH = stepW * p.stepAspect
  const space = stepW * p.linkSpace
  const x0 = (cx - (n * stepW + (n - 1) * space)) / 2
  const y0 = (cy - stepH) / 2
  const out: DgmBox[] = []
  for (let i = 0; i < n; i++) {
    const x = x0 + i * (stepW + space)
    out.push({ kind: 'step', x, y: y0, cx: stepW, cy: stepH })
    if (i === n - 1) break
    const pad = space * p.linkPad
    out.push({
      kind: 'link',
      x: x + stepW + pad,
      y: y0 + (stepH - space * p.linkThickness) / 2,
      cx: space - 2 * pad,
      cy: space * p.linkThickness,
    })
  }
  return out
}

export interface DgmDrawingOptions {
  /** the definition the diagram has; the current one when left out */
  version?: DgmLayoutVersion
  /** the diagram's colours part, for the fill and outline of its shapes */
  colorsXml?: string
  /** the Latin face of the theme's minor font, which the text is of unless a run names another */
  face?: string
  /** the diagram's quick style part: the drawing is styled for one this app wrote */
  quickStyleXml?: string
  /** a colour element as the slide's theme resolves it, #RRGGBB or #RRGGBBAA: for colours between two of a list */
  resolveColor?: (colorXml: string) => string | undefined
  /** the drawing is then shown as its mirror image, for a diagram that runs right to left */
  mirrored?: boolean
}

/** The drawing of a Basic Process, by the definition the file has */
export function buildBasicProcessDrawingXml(
  dataXml: string,
  cx: number,
  cy: number,
  opts: DgmDrawingOptions = {},
): string {
  const version = opts.version ?? DGM_LAYOUT_VERSION
  const p = PROCESS[version]
  const colors = readDgmColors(opts.colorsXml)
  const tree = readDgmDataTree(dataXml)
  const n = Math.max(tree.length, 1)
  const boxes = basicProcessBoxes(n, cx, cy, version)
  const steps = boxes.filter((b) => b.kind === 'step')
  const lines = tree.map(nodeLines)
  const textOf = (box: DgmBox) => (version === 1 ? box : textBox(box, p.corner))
  const textArea = textOf(steps[0]!)
  const sizePt = fitFontPt(lines, textArea.cx, textArea.cy, version, opts.face)
  const inset = Math.round(p.margin * sizePt * EMU_PER_PT)
  const corner = Math.round(p.corner * 100000)
  const outline = colors.line
    ? `<a:ln w="12700"><a:solidFill>${colors.line}</a:solidFill></a:ln>`
    : '<a:ln><a:noFill/></a:ln>'
  // the arrow as PowerPoint's connector draws it: a shaft 0.6 of its thickness
  const arrowGeom =
    version === 1
      ? '<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>'
      : '<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 60000"/><a:gd name="adj2" fmla="val 50000"/></a:avLst></a:prstGeom>'

  const shapes = tree.map((node, i) => {
    const box = steps[i]!
    const alone = lines[i]!.length === 1
    const paragraphs = lines[i]!.map((l) =>
      version === 1 ? paragraphXmlV1(l, sizePt) : paragraphXml(l, sizePt, alone),
    ).join('')
    const anchor = version === 1 || alone ? 'ctr' : 't'
    const step =
      `<dsp:sp modelId="${escapeXmlAttr(node.modelId)}">${DSP_NV}<dsp:spPr>${xfrm('a:xfrm', box)}` +
      `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${corner}"/></a:avLst></a:prstGeom>` +
      `<a:solidFill>${colors.fill}</a:solidFill>${outline}</dsp:spPr>` +
      shapeStyleXml('dsp', 2, 1, 'lt1', dgmLabelText(opts.colorsXml, 'node1')) +
      `<dsp:txBody><a:bodyPr wrap="square" lIns="${inset}" tIns="${inset}" rIns="${inset}" bIns="${inset}" anchor="${anchor}">` +
      `<a:noAutofit/></a:bodyPr><a:lstStyle/>${paragraphs}</dsp:txBody>` +
      `${xfrm('dsp:txXfrm', textOf(box))}</dsp:sp>`
    const arrowBox = boxes[boxes.indexOf(box) + 1]
    if (arrowBox?.kind !== 'link') return step
    const arrow =
      `<dsp:sp modelId="${escapeXmlAttr(node.sibTransId ?? `${node.modelId}-link`)}">${DSP_NV}<dsp:spPr>${xfrm('a:xfrm', arrowBox)}` +
      arrowGeom +
      `<a:solidFill>${colors.linkFill}</a:solidFill><a:ln><a:noFill/></a:ln></dsp:spPr>` +
      shapeStyleXml('dsp', 0, 1, 'lt1', dgmLabelText(opts.colorsXml, 'sibTrans2D1')) +
      '</dsp:sp>'
    return step + arrow
  })
  return dgmDrawingXml(shapes.join(''))
}

/** A drawing part around its shapes */
export const dgmDrawingXml = (shapes: string): string =>
  `${XML_DECL}<dsp:drawing xmlns:dgm="${DGM_NS}" xmlns:dsp="${DSP_NS}" xmlns:a="${A_NS}">` +
  '<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>' +
  `${shapes}</dsp:spTree></dsp:drawing>`
